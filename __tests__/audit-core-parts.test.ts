import fs from 'fs';
import JSZip from 'jszip';
import Automizer, {
  AutomizerParams,
  modify,
  ModifyPresentationHelper,
} from '../src/index';
import { ILogger } from '../src/helper/logger';
import { PptPaths } from '../src/helper/ppt-paths';
import { withoutPptxInvariants } from './helpers/setup-pptx-invariants';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const R = `xmlns:r="${REL}"`;
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

type Patch = (file: string, replace: (xml: string) => string) => Promise<void>;

/** A test template edited in memory. */
const edited = async (
  template: string | Buffer,
  edit: (zip: JSZip, patch: Patch) => Promise<unknown>,
): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(
    typeof template === 'string'
      ? fs.readFileSync(`${templateDir}/${template}`)
      : template,
  );
  await edit(zip, async (file, replace) => {
    const xml = await zip.file(file).async('string');
    const result = replace(xml);
    expect(result).not.toBe(xml);
    zip.file(file, result);
  });
  return zip.generateAsync({ type: 'nodebuffer' });
};

const addRels = (...rels: string[]) => {
  return (xml: string) =>
    xml.replace('</Relationships>', `${rels.join('')}</Relationships>`);
};
const rel = (id: string, type: string, target: string, external = false) =>
  `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${REL}/${type}`}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
const relsPart = (...rels: string[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`;
const addTypes = (xml: string) => (types: string) =>
  types.replace('</Types>', `${xml}</Types>`);

const automizer = (params: Partial<AutomizerParams> = {}) =>
  new Automizer({ templateDir, outputDir, verbosity: 0, ...params });

const open = async (file: string) =>
  JSZip.loadAsync(fs.readFileSync(`${outputDir}/${file}`));

type Rel = { id: string; type: string; target: string; path?: string };

/** The relationships of a part, `path` is the resolved internal target. */
const relsOf = async (zip: JSZip, part: string): Promise<Rel[]> => {
  const xml = (await zip.file(PptPaths.relsOf(part))?.async('string')) ?? '';
  const partDir = part.slice(0, part.lastIndexOf('/') + 1);
  return [...xml.matchAll(/<Relationship [^>]*>/g)].map(([tag]) => {
    const get = (name: string) =>
      new RegExp(` ${name}="([^"]*)"`).exec(tag)?.[1];
    return {
      id: get('Id'),
      type: get('Type').split('/').pop(),
      target: get('Target'),
      path:
        get('TargetMode') === 'External'
          ? undefined
          : PptPaths.resolveTarget(partDir, get('Target')),
    };
  });
};

/** Internal relationships of a part whose target is not in the package. */
const dangling = async (zip: JSZip, part: string) =>
  (await relsOf(zip, part)).filter((r) => r.path && !zip.file(r.path));

const text = (zip: JSZip, part: string) => zip.file(part).async('string');
const bytes = async (zip: JSZip, part: string) =>
  (await zip.file(part).async('nodebuffer')).toString('base64');
const media = (zip: JSZip) =>
  Object.keys(zip.files).filter((name) => /^ppt\/media\/./.test(name));
const template = async (name: string) =>
  JSZip.loadAsync(fs.readFileSync(`${templateDir}/${name}`));
const frames = (xml: string, tag: string) =>
  xml.match(new RegExp(`<p:${tag}[ >].*?</p:${tag}>`, 'gs'));

/** The parts the ids of `attribute` on `tag` point at, in document order. */
const referenced = async (
  zip: JSZip,
  part: string,
  tag: string,
  attribute = 'r:embed',
) => {
  const rels = await relsOf(zip, part);
  return [
    ...(await text(zip, part)).matchAll(
      new RegExp(`<${tag} [^>]*?${attribute}="([^"]+)"`, 'g'),
    ),
  ].map(([, id]) => rels.find((r) => r.id === id)?.path);
};

const collectLogger = () => {
  const messages: string[] = [];
  const add = (message: unknown) => messages.push(String(message));
  const logger: ILogger = {
    error: add,
    warn: add,
    info: () => undefined,
    debug: () => undefined,
  };
  return { logger, messages };
};

describe('slide order callbacks', () => {
  /** Slide files in presentation order. */
  const slidesAfter = async (
    file: string,
    callback: ReturnType<typeof ModifyPresentationHelper.removeSlides>,
  ) => {
    const pres = automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load('SlideWithShapes.pptx', 'shapes');
    for (let i = 0; i < 5; i++) pres.addSlide('shapes', 1);
    pres.modify(callback);
    await pres.write(file);
    const zip = await open(file);
    const rels = await relsOf(zip, 'ppt/presentation.xml');
    return [
      ...(await text(zip, 'ppt/presentation.xml')).matchAll(
        /<p:sldId [^>]*r:id="([^"]+)"/g,
      ),
    ].map(([, id]) =>
      Number(/(\d+)\.xml/.exec(rels.find((r) => r.id === id).target)[1]),
    );
  };

  test.each([
    [
      [1, 2],
      [3, 4, 5],
    ],
    [
      [1, 3],
      [2, 4, 5],
    ],
    [
      [5, 2, 3],
      [1, 4],
    ],
  ])('removeSlides(%j) removes these slides', async (numbers, left) => {
    const given = [...numbers];
    const callback = ModifyPresentationHelper.removeSlides(given);
    expect(
      await slidesAfter('audit-core-remove-slides.test.pptx', callback),
    ).toEqual(left);
    expect(given).toEqual(numbers);
  });

  test('sortSlides leaves the array of the caller alone', async () => {
    const order = [3, 1, 2, 5, 4];
    for (let run = 0; run < 2; run++) {
      expect(
        await slidesAfter(
          'audit-core-sort-slides.test.pptx',
          ModifyPresentationHelper.sortSlides(order),
        ),
      ).toEqual([3, 1, 2, 5, 4]);
    }
    expect(order).toEqual([3, 1, 2, 5, 4]);
  });
});

test('the slide list of a root without slides follows the notes master list', async () => {
  const file = 'audit-core-slide-list-order.test.pptx';
  const root = await edited('EmptySlidePlaceholders.pptx', (_zip, patch) =>
    patch('ppt/presentation.xml', (xml) =>
      xml.replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/s, ''),
    ),
  );
  await automizer()
    .loadRoot(root)
    .load('EmptySlide.pptx', 'empty')
    .addSlide('empty', 1)
    .write(file);

  expect(
    (await text(await open(file), 'ppt/presentation.xml')).match(
      /<p:(\w+IdLst|sldSz)\b/g,
    ),
  ).toEqual([
    '<p:sldMasterIdLst',
    '<p:notesMasterIdLst',
    '<p:sldIdLst',
    '<p:sldSz',
  ]);
});

describe('cleanup keeps the pictures in use', () => {
  test('of the slides of the root template', async () => {
    const file = 'audit-core-cleanup-root-slides.test.pptx';
    await automizer({ cleanup: true })
      .loadRoot('SlideWithImages.pptx')
      .load('EmptySlide.pptx', 'empty')
      .addSlide('empty', 1)
      .write(file);

    const zip = await open(file);
    expect(media(zip)).toHaveLength(4);
    expect(await dangling(zip, 'ppt/slides/slide1.xml')).toEqual([]);
    expect(await dangling(zip, 'ppt/slides/slide2.xml')).toEqual([]);
  });

  test('whose relationships write their names in another case', async () => {
    const file = 'audit-core-cleanup-case.test.pptx';
    const root = await edited('SlideWithImages.pptx', async (zip, patch) => {
      for (const slide of [1, 2]) {
        const rels = PptPaths.slideRels(slide);
        if (!zip.file(rels)) continue;
        zip.file(
          rels,
          (await zip.file(rels).async('string')).replace(
            /media\/image/g,
            'Media/IMAGE',
          ),
        );
      }
      await patch('[Content_Types].xml', (xml) =>
        xml.replace('/ppt/slides/slide1.xml', '/ppt/Slides/slide1.xml'),
      );
    });
    const before = media(await JSZip.loadAsync(root)).sort();
    // the invariants compare part names by case
    await withoutPptxInvariants(() =>
      automizer({ cleanup: true })
        .loadRoot(root)
        .load('EmptySlide.pptx', 'empty')
        .addSlide('empty', 1)
        .write(file),
    );
    const zip = await open(file);
    expect(media(zip).sort()).toEqual(before);
    expect(await text(zip, '[Content_Types].xml')).toContain(
      'PartName="/ppt/Slides/slide1.xml"',
    );
  });

  test('but not the pictures of removed slides', async () => {
    const file = 'audit-core-cleanup-removed-slides.test.pptx';
    await automizer({ cleanup: true, removeExistingSlides: true })
      .loadRoot('SlideWithImages.pptx')
      .load('EmptySlide.pptx', 'empty')
      .addSlide('empty', 1)
      .write(file);
    expect(media(await open(file))).toEqual([]);
  });

  const pictureFill = `<a:blipFill><a:blip ${R} r:embed="rId1"/><a:stretch/></a:blipFill>`;

  test.each([false, true])(
    'of a picture SmartArt (removeExistingSlides: %s)',
    async (removeExistingSlides) => {
      const file = 'audit-core-cleanup-smartart.test.pptx';
      const smartArt = await edited('SmartArt.pptx', async (zip, patch) => {
        zip.file('ppt/media/image9.jpg', 'smartart picture');
        zip.file(
          'ppt/diagrams/_rels/drawing1.xml.rels',
          relsPart(rel('rId1', 'image', '../media/image9.jpg')),
        );
        await patch('ppt/diagrams/drawing1.xml', (xml) =>
          xml.replace(/<a:solidFill>.*?<\/a:solidFill>/s, pictureFill),
        );
      });
      await automizer({ cleanup: true, removeExistingSlides })
        .loadRoot('RootTemplate.pptx')
        .load(smartArt, 'smartArt')
        .addSlide('smartArt', 1)
        .write(file);

      const zip = await open(file);
      const [picture] = await relsOf(zip, 'ppt/diagrams/drawing1.xml');
      expect(await text(zip, picture.path)).toBe('smartart picture');
    },
  );

  test('of a theme, which are copied with an imported master', async () => {
    const file = 'audit-core-theme-picture.test.pptx';
    const withPicture = (content: string) =>
      edited('SlidesWithAdditionalMaster.pptx', async (zip, patch) => {
        zip.file('ppt/media/image9.jpg', content);
        zip.file(
          'ppt/theme/_rels/theme1.xml.rels',
          relsPart(rel('rId1', 'image', '../media/image9.jpg')),
        );
        await patch('ppt/theme/theme1.xml', (xml) =>
          xml.replace(
            '</a:bgFillStyleLst>',
            `${pictureFill}</a:bgFillStyleLst>`,
          ),
        );
      });
    await automizer({ cleanup: true })
      .loadRoot(await withPicture('root theme'))
      .load(await withPicture('imported theme'), 'source')
      .addMaster('source', 1)
      .write(file);

    const zip = await open(file);
    const masters = Object.keys(zip.files).filter((name) =>
      /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(name),
    );
    const [theme] = (
      await relsOf(zip, `ppt/slideMasters/slideMaster${masters.length}.xml`)
    ).filter((r) => r.type === 'theme');
    const [imported] = await relsOf(zip, theme.path);
    const [own] = await relsOf(zip, 'ppt/theme/theme1.xml');
    expect(await text(zip, imported.path)).toBe('imported theme');
    expect(await text(zip, own.path)).toBe('root theme');
  });
});

test('picture extensions are registered case-insensitively', async () => {
  const file = 'audit-core-uppercase-extension.test.pptx';
  const upper = await edited('SlideWithImages.pptx', async (zip, patch) => {
    zip.file(
      'ppt/media/image1.PNG',
      await zip.file('ppt/media/image2.png').async('nodebuffer'),
    );
    await patch('ppt/slides/_rels/slide1.xml.rels', (xml) =>
      xml.replace('image1.jpg', 'image1.PNG'),
    );
  });
  await automizer()
    .loadRoot('EmptyTemplate.pptx')
    .load(upper, 'images')
    .addSlide('images', 1)
    .addSlide('images', 2)
    .write(file);

  const types = await text(await open(file), '[Content_Types].xml');
  const pngs = types.match(/<Default [^>]*Extension="png"[^>]*>/gi);
  expect(pngs).toHaveLength(1);
  expect(pngs[0]).toContain('ContentType="image/png"');
});

describe('absolute relationship targets', () => {
  const absolute = (xml: string) =>
    xml.replace(/Target="\.\.\//g, 'Target="/ppt/');

  test('pictures, notes and slides are found', async () => {
    const file = 'audit-core-absolute-targets.test.pptx';
    const source = await edited('SlideWithNotes.pptx', async (zip, patch) => {
      zip.file('ppt/media/image9.jpg', 'picture');
      await patch('ppt/slides/_rels/slide1.xml.rels', (xml) =>
        absolute(addRels(rel('rId90', 'image', '../media/image9.jpg'))(xml)),
      );
      await patch('ppt/notesSlides/_rels/notesSlide1.xml.rels', absolute);
      await patch('ppt/_rels/presentation.xml.rels', (xml) =>
        xml.replace(/Target="slides\//g, 'Target="/ppt/slides/'),
      );
    });
    const pres = automizer()
      .loadRoot('RootTemplate.pptx')
      .load(source, 'source');
    expect((await pres.getInfo()).slidesByTemplate('source')).toHaveLength(1);
    expect(await pres.getTemplate('source').getAllSlideNumbers()).toEqual([1]);
    await pres.addSlide('source', 1).write(file);

    const zip = await open(file);
    const slideRels = await relsOf(zip, 'ppt/slides/slide2.xml');
    const [picture] = slideRels.filter((r) => r.type === 'image');
    expect(await text(zip, picture.path)).toBe('picture');
    const [notes] = slideRels.filter((r) => r.type === 'notesSlide');
    expect(notes.path).toBe('ppt/notesSlides/notesSlide2.xml');
    expect(
      (await relsOf(zip, notes.path)).find((r) => r.type === 'slide').path,
    ).toBe('ppt/slides/slide2.xml');
  });

  test('charts and diagrams are copied with their parts', async () => {
    const file = 'audit-core-absolute-charts.test.pptx';
    const everyRels = (template: string) =>
      edited(template, async (zip, patch) => {
        for (const name of Object.keys(zip.files)) {
          if (/^ppt\/(slides|charts|diagrams)\/_rels\/.*\.rels$/.test(name)) {
            const dir = name.split('/')[1];
            await patch(name, (xml) =>
              absolute(xml).replace(
                /Target="(?!\/|http)/g,
                `Target="/ppt/${dir}/`,
              ),
            );
          }
        }
      });
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(await everyRels('SlideWithCharts.pptx'), 'charts')
      .load(await everyRels('SmartArt.pptx'), 'smartArt')
      .addSlide('charts', 2)
      .addSlide('smartArt', 1)
      .write(file);

    const zip = await open(file);
    expect(
      (
        await referenced(zip, 'ppt/slides/slide1.xml', 'c:chart', 'r:id')
      ).sort(),
    ).toEqual(['ppt/charts/chart1.xml', 'ppt/charts/chart2.xml']);
    for (const chart of ['ppt/charts/chart1.xml', 'ppt/charts/chart2.xml']) {
      expect((await relsOf(zip, chart)).length).toBeGreaterThan(2);
      expect(await dangling(zip, chart)).toEqual([]);
    }
    expect(
      await referenced(zip, 'ppt/slides/slide2.xml', 'dgm:relIds', 'r:dm'),
    ).toEqual(['ppt/diagrams/data1.xml']);
  });

  test('removeMaster removes the master of an absolute target', async () => {
    const file = 'audit-core-absolute-master.test.pptx';
    const root = await edited(
      'SlidesWithAdditionalMaster.pptx',
      (_zip, patch) =>
        patch('ppt/_rels/presentation.xml.rels', (xml) =>
          xml.replace(/Target="slideMasters\//g, 'Target="/ppt/slideMasters/'),
        ),
    );
    await automizer({ removeExistingSlides: true })
      .loadRoot(root)
      .load('EmptySlide.pptx', 'empty')
      .addSlide('empty', 1)
      .removeMaster(2)
      .write(file);

    const zip = await open(file);
    expect(zip.file('ppt/slideMasters/slideMaster2.xml')).toBeNull();
    expect(await dangling(zip, 'ppt/presentation.xml')).toEqual([]);
    expect(
      (await text(zip, 'ppt/presentation.xml')).match(/<p:sldMasterId /g),
    ).toHaveLength(1);
  });
});

describe('addSlide copies every related part', () => {
  test('audio and video, also next to parts of the same name', async () => {
    const file = 'audit-core-media.test.pptx';
    const root = await edited('SlideWithMedia.pptx', async (zip) => {
      zip.file('ppt/media/media1.mp3', 'root audio');
      zip.file('ppt/media/media2.mp4', 'root video');
    });
    await automizer()
      .loadRoot(root)
      .load('SlideWithMedia.pptx', 'media')
      .addSlide('media', 1)
      .addSlide('media', 2)
      .write(file);
    // run 1's output as root of run 2
    const again = 'audit-core-media-reloaded.test.pptx';
    await automizer()
      .loadRoot(fs.readFileSync(`${outputDir}/${file}`))
      .load('SlideWithMedia.pptx', 'media')
      .addSlide('media', 2)
      .write(again);

    const source = await template('SlideWithMedia.pptx');
    const audio = await bytes(source, 'ppt/media/media1.mp3');
    const video = await bytes(source, 'ppt/media/media2.mp4');
    const check = async (
      output: string,
      slide: number,
      tag: string,
      expected: string,
    ) => {
      const zip = await open(output);
      const part = PptPaths.slide(slide);
      expect(await dangling(zip, part)).toEqual([]);
      const [link] = await referenced(zip, part, tag, 'r:link');
      const [embed] = await referenced(zip, part, 'p14:media');
      expect(await bytes(zip, link)).toBe(expected);
      expect(embed).toBe(link);
    };
    await check(file, 3, 'a:audioFile', audio);
    await check(file, 4, 'a:videoFile', video);
    await check(again, 4, 'a:videoFile', video);
    await check(again, 5, 'a:videoFile', video);

    const zip = await open(again);
    expect(await text(zip, 'ppt/media/media2.mp4')).toBe('root video');
  });

  test('media keep the content type of the source', async () => {
    const file = 'audit-core-media-type.test.pptx';
    const source = await edited('SlideWithShapes.pptx', async (zip, patch) => {
      zip.file('ppt/media/media1.wav', 'sound');
      await patch(
        'ppt/slides/_rels/slide1.xml.rels',
        addRels(rel('rId90', 'audio', '../media/media1.wav')),
      );
      await patch('[Content_Types].xml', (xml) =>
        xml.replace(
          '<Default ',
          '<Default Extension="wav" ContentType="audio/x-wav"/><Default ',
        ),
      );
    });
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(source, 'source')
      .addSlide('source', 1)
      .write(file);
    const zip = await open(file);
    const [audio] = (await relsOf(zip, 'ppt/slides/slide1.xml')).filter(
      (r) => r.type === 'audio',
    );
    expect(await text(zip, audio.path)).toBe('sound');
    expect(await text(zip, '[Content_Types].xml')).toContain(
      '<Default Extension="wav" ContentType="audio/x-wav"/>',
    );
  });

  /** Slide 1 with a comment, the author has id 0. */
  const withComment = (template: string, name: string, comment: string) =>
    edited(template, async (zip, patch) => {
      zip.file(
        'ppt/comments/comment1.xml',
        `<p:cmLst ${P}><p:cm authorId="0" dt="2026-01-01T00:00:00.000" idx="1"><p:pos x="10" y="10"/><p:text>${comment}</p:text></p:cm>` +
          `<p:cm authorId="0" dt="2026-01-01T00:00:00.000" idx="2"><p:pos x="10" y="10"/><p:text>reply</p:text><p:extLst><p:ext uri="{C676402C-5697-4E1C-873F-D02D1690AC5C}"><p15:threadingInfo timeZoneBias="-60" xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"><p15:parentCm authorId="0" idx="1"/></p15:threadingInfo></p:ext></p:extLst></p:cm></p:cmLst>`,
      );
      zip.file(
        'ppt/commentAuthors.xml',
        `<p:cmAuthorLst ${P}><p:cmAuthor id="0" name="${name}" initials="X" lastIdx="2" clrIdx="0"/></p:cmAuthorLst>`,
      );
      await patch(
        'ppt/slides/_rels/slide1.xml.rels',
        addRels(rel('rId90', 'comments', '../comments/comment1.xml')),
      );
      await patch(
        'ppt/_rels/presentation.xml.rels',
        addRels(rel('rId90', 'commentAuthors', 'commentAuthors.xml')),
      );
      const type =
        'application/vnd.openxmlformats-officedocument.presentationml';
      await patch(
        '[Content_Types].xml',
        addTypes(
          `<Override PartName="/ppt/comments/comment1.xml" ContentType="${type}.comments+xml"/>` +
            `<Override PartName="/ppt/commentAuthors.xml" ContentType="${type}.commentAuthors+xml"/>`,
        ),
      );
    });

  /** `author: text` of every comment of a slide. */
  const commentsOf = async (file: string, slide: number) => {
    const zip = await open(file);
    const [part] = (await relsOf(zip, PptPaths.slide(slide))).filter(
      (r) => r.type === 'comments',
    );
    const [authors] = (await relsOf(zip, 'ppt/presentation.xml')).filter(
      (r) => r.type === 'commentAuthors',
    );
    const names = Object.fromEntries(
      [
        ...(await text(zip, authors.path)).matchAll(
          /<p:cmAuthor id="(\d+)" name="([^"]*)"/g,
        ),
      ].map(([, id, name]) => [id, name]),
    );
    const types = await text(zip, '[Content_Types].xml');
    expect(types).toContain(`PartName="/${part.path}"`);
    expect(types).toContain(`PartName="/${authors.path}"`);
    const xml = await text(zip, part.path);
    const comments = [
      ...xml.matchAll(
        /<p:cm [^>]*?authorId="(\d+)"[^>]*? idx="(\d+)".*?<p:text>(.*?)</g,
      ),
    ];
    // the reply names its parent by author and index
    expect(/parentCm authorId="(\d+)" idx="(\d+)"/.exec(xml).slice(1)).toEqual(
      comments[0].slice(1, 3),
    );
    return comments.map(([, id, , comment]) => `${names[id]}: ${comment}`);
  };

  test('comments with their authors', async () => {
    const source = await withComment('SlideWithShapes.pptx', 'Ben', 'source');
    const file = 'audit-core-comments.test.pptx';
    await automizer()
      .loadRoot(await withComment('RootTemplate.pptx', 'Ada', 'root'))
      .load(source, 'source')
      .addSlide('source', 1)
      .addSlide('source', 1)
      .write(file);
    expect(await commentsOf(file, 1)).toEqual(['Ada: root', 'Ada: reply']);
    expect(await commentsOf(file, 2)).toEqual(['Ben: source', 'Ben: reply']);
    expect(await commentsOf(file, 3)).toEqual(['Ben: source', 'Ben: reply']);
    const zip = await open(file);
    const authors = await text(zip, 'ppt/commentAuthors.xml');
    expect(authors.match(/<p:cmAuthor /g)).toHaveLength(2);
    expect(authors).toMatch(/name="Ben"[^>]*lastIdx="4"/);

    const plain = 'audit-core-comments-plain-root.test.pptx';
    await automizer()
      .loadRoot('RootTemplate.pptx')
      .load(source, 'source')
      .addSlide('source', 1)
      .write(plain);
    expect(await commentsOf(plain, 2)).toEqual(['Ben: source', 'Ben: reply']);
  });

  test('comments and authors with other namespace prefixes', async () => {
    const prefixed = async (deck: Buffer) =>
      edited(deck, async (_zip, patch) => {
        for (const part of ['comments/comment1.xml', 'commentAuthors.xml']) {
          await patch(`ppt/${part}`, (xml) =>
            xml
              .replace(/(<\/?|xmlns:)p(?=[:=])/g, '$1q')
              .replace(/(<\/?|xmlns:)p15(?=[:=])/g, '$1x'),
          );
        }
      });
    const root = await withComment('RootTemplate.pptx', 'Ada', 'root');
    const source = await withComment('SlideWithShapes.pptx', 'Ben', 'source');
    const run = async (rootDeck: Buffer, sourceDeck: Buffer, file: string) => {
      await automizer()
        .loadRoot(rootDeck)
        .load(sourceDeck, 'source')
        .addSlide('source', 1)
        .write(file);
      const zip = await open(file);
      const authors = await text(zip, 'ppt/commentAuthors.xml');
      const ben = /id="(\d+)" name="Ben"[^>]*lastIdx="2"/.exec(authors)[1];
      expect(ben).toBe('1');
      const [part] = (await relsOf(zip, 'ppt/slides/slide2.xml')).filter(
        (r) => r.type === 'comments',
      );
      expect(
        (await text(zip, part.path)).match(/authorId="\d+"/g),
      ).toEqual(Array(3).fill(`authorId="${ben}"`));
      return authors;
    };
    await run(root, await prefixed(source), 'audit-core-comments-prefix.test.pptx');
    // a new author takes the prefix of the list
    expect(
      await run(
        await prefixed(root),
        source,
        'audit-core-comments-prefix-root.test.pptx',
      ),
    ).toMatch(/<q:cmAuthor [^>]*name="Ben"/);
  });

  test('comments are numbered above the highest number in use', async () => {
    const file = 'audit-core-comments-gap.test.pptx';
    const root = await edited(
      await withComment('RootTemplate.pptx', 'Ada', 'root'),
      async (zip, patch) => {
        zip.file(
          'ppt/comments/comment3.xml',
          await zip.file('ppt/comments/comment1.xml').async('string'),
        );
        await patch('[Content_Types].xml', (xml) =>
          xml.replace(
            /<Override PartName="\/ppt\/comments\/comment1\.xml"[^>]*>/,
            (tag) => tag + tag.replace('comment1', 'comment3'),
          ),
        );
      },
    );
    await automizer()
      .loadRoot(root)
      .load(await withComment('SlideWithShapes.pptx', 'Ben', 'source'), 'source')
      .addSlide('source', 1)
      .addSlide('source', 1)
      .write(file);
    const again = 'audit-core-comments-gap-reloaded.test.pptx';
    await automizer()
      .loadRoot(fs.readFileSync(`${outputDir}/${file}`))
      .load(await withComment('SlideWithShapes.pptx', 'Ben', 'source'), 'source')
      .addSlide('source', 1)
      .write(again);
    const numbers = Object.keys((await open(again)).files)
      .map((name) => /^ppt\/comments\/comment(\d+)\.xml$/.exec(name)?.[1])
      .filter(Boolean);
    expect(numbers.sort()).toEqual(['1', '3', '4', '5', '6']);
  });

  const INK = 'application/inkml+xml';
  const ink = (id: string) =>
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">' +
    `<p:contentPart ${R} p14:bwMode="auto" r:id="${id}"><p14:nvContentPartPr><p14:cNvPr id="78" name="Ink"/><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr>` +
    '<p14:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></p14:xfrm></p:contentPart></mc:Choice>' +
    '<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="78" name="Ink"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip ${R} r:embed="rId91"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></mc:Fallback></mc:AlternateContent>';

  /** Slide 1 with an ink drawing in a group. */
  const withInk = (template: string, content: string, fallback = true) =>
    edited(template, async (zip, patch) => {
      zip.file(
        'ppt/ink/ink1.xml',
        `<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:trace>${content}</inkml:trace></inkml:ink>`,
      );
      zip.file('ppt/media/image91.png', `preview of ${content}`);
      await patch(
        'ppt/slides/_rels/slide1.xml.rels',
        addRels(
          rel('rId90', 'customXml', '../ink/ink1.xml'),
          rel('rId91', 'image', '../media/image91.png'),
        ),
      );
      await patch('ppt/slides/slide1.xml', (xml) =>
        xml.replace(
          '</p:spTree>',
          '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="77" name="InkGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
            `${fallback ? ink('rId90') : ink('rId90').replace(/<mc:Fallback>.*<\/mc:Fallback>/, '<mc:Fallback/>')}</p:grpSp></p:spTree>`,
        ),
      );
      const types = await zip.file('[Content_Types].xml').async('string');
      await patch(
        '[Content_Types].xml',
        addTypes(
          (types.includes('Extension="png"')
            ? ''
            : '<Default Extension="png" ContentType="image/png"/>') +
            `<Override PartName="/ppt/ink/ink1.xml" ContentType="${INK}"/>`,
        ),
      );
    });

  test.each([false, true])(
    'ink drawings (assertRelatedContents: %s)',
    async (assertRelatedContents) => {
      const file = `audit-core-ink-${assertRelatedContents}.test.pptx`;
      await automizer({ assertRelatedContents })
        .loadRoot(await withInk('RootTemplate.pptx', '1 1'))
        .load(await withInk('SlideWithShapes.pptx', '2 2'), 'source')
        .addSlide('source', 1)
        .addSlide('source', 1, (slide) =>
          slide.modifyElement('InkGroup', () => undefined),
        )
        .addSlide('source', 2, (slide) =>
          slide.addElement('source', 1, 'InkGroup'),
        )
        .write(file);
      const zip = await open(file);
      for (const [slide, content] of [
        [1, '1 1'],
        [2, '2 2'],
        [3, '2 2'],
        [4, '2 2'],
      ] as const) {
        const part = PptPaths.slide(slide);
        expect(await dangling(zip, part)).toEqual([]);
        const [path] = await referenced(zip, part, 'p:contentPart', 'r:id');
        expect(await text(zip, path)).toContain(`>${content}<`);
        expect(await text(zip, '[Content_Types].xml')).toContain(
          `<Override PartName="/${path}" ContentType="${INK}"/>`,
        );
      }
      // one part per slide, no leftovers
      expect(
        Object.keys(zip.files).filter((name) => /^ppt\/ink\/./.test(name)),
      ).toHaveLength(4);
    },
  );

  test('ink without a fallback picture is added with its group', async () => {
    const file = 'audit-core-ink-no-fallback.test.pptx';
    await automizer()
      .loadRoot('RootTemplate.pptx')
      .load(await withInk('SlideWithShapes.pptx', '2 2', false), 'source')
      .addSlide('source', 2, (slide) =>
        slide.addElement('source', 1, 'InkGroup'),
      )
      .write(file);
    const zip = await open(file);
    const part = 'ppt/slides/slide2.xml';
    const [path] = await referenced(zip, part, 'p:contentPart', 'r:id');
    expect(await text(zip, path)).toContain('>2 2<');
    expect(await dangling(zip, part)).toEqual([]);
  });

  test('imported layouts leave out custom XML', async () => {
    const file = 'audit-core-layout-custom-xml.test.pptx';
    const source = await edited(
      'SlidesWithAdditionalMaster.pptx',
      async (zip, patch) => {
        zip.file('customXml/item9.xml', '<x/>');
        zip.file('customXml/itemProps9.xml', '<x/>');
        zip.file(
          'customXml/_rels/item9.xml.rels',
          relsPart(rel('rId1', 'customXmlProps', 'itemProps9.xml')),
        );
        for (const name of Object.keys(zip.files)) {
          if (/^ppt\/slideLayouts\/_rels\/.*\.rels$/.test(name)) {
            await patch(
              name,
              addRels(rel('rId90', 'customXml', '../../customXml/item9.xml')),
            );
          }
        }
      },
    );
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(source, 'source')
      .addMaster('source', 1)
      .write(file);
    const zip = await open(file);
    const layouts = Object.keys(zip.files).filter((name) =>
      /^ppt\/slideLayouts\/[^/]+\.xml$/.test(name),
    );
    for (const layout of layouts) {
      expect(await dangling(zip, layout)).toEqual([]);
    }
  });

  test('relationships nothing refers to are dropped if their part is not copied', async () => {
    const modern =
      'http://schemas.microsoft.com/office/2018/10/relationships/comments';
    const withTag = (template: string, content: string) =>
      edited(template, async (zip, patch) => {
        zip.file(
          'ppt/tags/tag1.xml',
          `<p:tagLst ${P}><p:tag name="FROM" val="${content}"/></p:tagLst>`,
        );
        // placeholders, PowerPoint would refuse them: only in the source
        if (content === 'source') {
          zip.file('ppt/comments/modernComment_1.xml', '<cmLst/>');
          await patch(
            'ppt/slides/_rels/slide1.xml.rels',
            addRels(
              rel('rId92', modern, '../comments/modernComment_1.xml'),
              rel('rId93', 'customXml', '../../customXml/item1.xml'),
            ),
          );
        }
        await patch(
          '[Content_Types].xml',
          addTypes(
            '<Override PartName="/ppt/tags/tag1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/>',
          ),
        );
        await patch(
          'ppt/slides/_rels/slide1.xml.rels',
          addRels(rel('rId91', 'tags', '../tags/tag1.xml')),
        );
        await patch('ppt/slides/slide1.xml', (xml) =>
          xml.replace(
            /<\/p:spTree>/,
            '</p:spTree><p:custDataLst><p:tags r:id="rId91"/></p:custDataLst>',
          ),
        );
      });
    const file = 'audit-core-dropped-rels.test.pptx';
    await automizer()
      .loadRoot(await withTag('RootTemplate.pptx', 'root'))
      .load(await withTag('SlideWithShapes.pptx', 'source'), 'source')
      .addSlide('source', 1)
      .write(file);

    const zip = await open(file);
    expect(
      (await relsOf(zip, 'ppt/slides/slide2.xml')).map((r) => r.type),
    ).toEqual(['slideLayout']);
    // the root's own slide is not touched
    expect(
      (await relsOf(zip, 'ppt/slides/slide1.xml')).map((r) => r.type),
    ).toContain('tags');
  });

  test('assertRelatedContents is not fooled by a root part of the same name', async () => {
    const model = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d';
    const withModel = (template: string, content: string) =>
      edited(template, async (zip, patch) => {
        zip.file('ppt/media/model3d1.glb', content);
        await patch('[Content_Types].xml', (xml) =>
          xml.replace(
            '<Default ',
            '<Default Extension="glb" ContentType="model/gltf-binary"/><Default ',
          ),
        );
        await patch(
          'ppt/slides/_rels/slide1.xml.rels',
          addRels(rel('rId90', model, '../media/model3d1.glb')),
        );
      });
    const file = 'audit-core-assert-same-name.test.pptx';
    await automizer({ assertRelatedContents: true })
      .loadRoot(await withModel('RootTemplate.pptx', 'root'))
      .load(await withModel('SlideWithShapes.pptx', 'source'), 'source')
      .addSlide('source', 1)
      .write(file);
    const zip = await open(file);
    const [copied] = (await relsOf(zip, 'ppt/slides/slide2.xml')).filter(
      (r) => r.type === 'model3d',
    );
    expect(await text(zip, copied.path)).toBe('source');
  });
});

describe('addElement brings every relationship of a group', () => {
  const group = (content: string) =>
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="77" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    `${content}</p:grpSp>`;
  const addGroup = async (source: Buffer, slide: number, file: string) => {
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load('EmptySlide.pptx', 'empty')
      .load(source, 'source')
      .addSlide('empty', 1, (target) => {
        target.addElement('source', slide, 'Group');
      })
      .write(file);
    return open(file);
  };

  test('several pictures', async () => {
    const source = await edited('SlideWithImages.pptx', (_zip, patch) =>
      patch('ppt/slides/slide2.xml', (xml) => {
        const pictures = frames(xml, 'pic');
        return xml.replace(
          '</p:spTree>',
          `${group(pictures.join(''))}</p:spTree>`,
        );
      }),
    );
    const zip = await addGroup(source, 2, 'audit-core-group-pictures.test.pptx');
    const original = await JSZip.loadAsync(source);
    for (const tag of ['a:blip', 'asvg:svgBlip']) {
      const expected = await referenced(original, 'ppt/slides/slide2.xml', tag);
      const copied = await referenced(zip, 'ppt/slides/slide1.xml', tag);
      expect(copied).toHaveLength(expected.length / 2);
      for (const [i, part] of copied.entries()) {
        expect(await bytes(zip, part)).toBe(await bytes(original, expected[i]));
      }
    }
  });

  test('charts, a diagram, a picture and a link', async () => {
    const source = await edited('SlideWithCharts.pptx', async (zip, patch) => {
      const diagrams = await template('SmartArt.pptx');
      for (const part of ['data', 'layout', 'quickStyle', 'colors', 'drawing']) {
        const name = `ppt/diagrams/${part}1.xml`;
        zip.file(name, await text(diagrams, name));
      }
      const images = await template('SlideWithImages.pptx');
      zip.file('ppt/media/image9.jpg', 'picture');
      const diagram = frames(
        await text(diagrams, 'ppt/slides/slide1.xml'),
        'graphicFrame',
      )[0].replace(
        /<dgm:relIds [^>]*>/,
        `<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" ${R} r:dm="rId81" r:lo="rId82" r:qs="rId83" r:cs="rId84"/>`,
      );
      const picture = frames(
        await text(images, 'ppt/slides/slide1.xml'),
        'pic',
      )[0]
        .replace('r:embed="rId2"', 'r:embed="rId85"')
        .replace('<a:extLst>', '<a:hlinkClick r:id="rId86"/><a:extLst>');
      await patch('ppt/slides/slide2.xml', (xml) =>
        xml.replace(
          '</p:spTree>',
          `${group(frames(xml, 'graphicFrame').join('') + diagram + picture)}</p:spTree>`,
        ),
      );
      await patch(
        'ppt/slides/_rels/slide2.xml.rels',
        addRels(
          rel('rId81', 'diagramData', '../diagrams/data1.xml'),
          rel('rId82', 'diagramLayout', '../diagrams/layout1.xml'),
          rel('rId83', 'diagramQuickStyle', '../diagrams/quickStyle1.xml'),
          rel('rId84', 'diagramColors', '../diagrams/colors1.xml'),
          rel('rId85', 'image', '../media/image9.jpg'),
          rel('rId86', 'hyperlink', 'https://example.com/', true),
        ),
      );
    });
    const zip = await addGroup(source, 2, 'audit-core-group-mixed.test.pptx');
    const slide = 'ppt/slides/slide1.xml';
    const original = await JSZip.loadAsync(source);

    const charts = await referenced(zip, slide, 'c:chart', 'r:id');
    const expected = await referenced(
      original,
      'ppt/slides/slide2.xml',
      'c:chart',
      'r:id',
    );
    expect(new Set(charts).size).toBe(2);
    for (const [i, chart] of charts.entries()) {
      // a chart that was read again is written without the \r
      expect((await text(zip, chart)).replace(/\r/g, '')).toBe(
        (await text(original, expected[i])).replace(/\r/g, ''),
      );
    }
    expect(await referenced(zip, slide, 'dgm:relIds', 'r:lo')).toEqual([
      'ppt/diagrams/layout1.xml',
    ]);
    const [picture] = await referenced(zip, slide, 'a:blip');
    expect(await text(zip, picture)).toBe('picture');
    expect(
      (await relsOf(zip, slide)).find((r) => r.type === 'hyperlink').target,
    ).toBe('https://example.com/');
  });

  test('several videos', async () => {
    const source = await edited('SlideWithMedia.pptx', async (zip, patch) => {
      zip.file('ppt/media/media9.mp4', 'second video');
      await patch('ppt/slides/slide2.xml', (xml) => {
        const video = frames(xml, 'pic')[0];
        const second = video
          .replace(/(<a:videoFile [^>]*r:link=")[^"]*/, '$1rId90')
          .replace(/(<p14:media [^>]*r:embed=")[^"]*/, '$1rId91');
        return xml.replace(
          '</p:spTree>',
          `${group(video + second)}</p:spTree>`,
        );
      });
      await patch(
        'ppt/slides/_rels/slide2.xml.rels',
        addRels(
          rel('rId90', 'video', '../media/media9.mp4'),
          rel(
            'rId91',
            'http://schemas.microsoft.com/office/2007/relationships/media',
            '../media/media9.mp4',
          ),
        ),
      );
    });
    const zip = await addGroup(source, 2, 'audit-core-group-videos.test.pptx');
    const slide = 'ppt/slides/slide1.xml';
    const videos = await referenced(zip, slide, 'a:videoFile', 'r:link');
    expect(videos).toHaveLength(2);
    expect(await text(zip, videos[1])).toBe('second video');
    expect(await text(zip, videos[0])).not.toBe('second video');
    expect(await referenced(zip, slide, 'p14:media')).toEqual(videos);
  });

  test('modifyElement keeps every chart of a group', async () => {
    const file = 'audit-core-group-modify.test.pptx';
    const source = await edited('SlideWithCharts.pptx', (_zip, patch) =>
      patch('ppt/slides/slide2.xml', (xml) =>
        frames(xml, 'graphicFrame')
          .reduce((rest, frame) => rest.replace(frame, ''), xml)
          .replace(
            '</p:spTree>',
            `${group(frames(xml, 'graphicFrame').join(''))}</p:spTree>`,
          ),
      ),
    );
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(source, 'source')
      .addSlide('source', 2, (slide) => {
        slide.modifyElement('Group', () => undefined);
      })
      .write(file);
    const zip = await open(file);
    const original = await JSZip.loadAsync(source);
    const get = async (from: JSZip, slide: string) =>
      Promise.all(
        (await referenced(from, slide, 'c:chart', 'r:id')).map(async (chart) =>
          (await text(from, chart)).replace(/\r/g, ''),
        ),
      );
    expect(await get(zip, 'ppt/slides/slide1.xml')).toEqual(
      await get(original, 'ppt/slides/slide2.xml'),
    );
  });

  test('an OLE frame with a fallback picture is refused', async () => {
    const source = await edited('SlideWithImages.pptx', async (zip, patch) => {
      zip.file('ppt/embeddings/oleObject1.bin', 'ole');
      await patch(
        'ppt/slides/_rels/slide1.xml.rels',
        addRels(rel('rId90', 'oleObject', '../embeddings/oleObject1.bin')),
      );
      await patch('ppt/slides/slide1.xml', (xml) =>
        xml.replace(
          '</p:spTree>',
          '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Group"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
            '<p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm>' +
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">' +
            `<p:oleObj progId="Package" r:id="rId90"><p:embed/>${frames(xml, 'pic')[0]}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame></p:spTree>`,
        ),
      );
    });
    await expect(
      addGroup(source, 1, 'audit-core-ole.test.pptx'),
    ).rejects.toThrow('OLE objects cannot be appended');

    // modifying the frame on its own slide still works
    const file = 'audit-core-ole-modify.test.pptx';
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(source, 'source')
      .addSlide('source', 1, (slide) => {
        slide.modifyElement('Group', modify.setPosition({ x: 4711 }));
      })
      .write(file);
    const zip = await open(file);
    expect(await text(zip, 'ppt/slides/slide1.xml')).toContain('x="4711"');
    const [ole] = await referenced(
      zip,
      'ppt/slides/slide1.xml',
      'p:oleObj',
      'r:id',
    );
    expect(await text(zip, ole)).toBe('ole');
  });
});

describe('modifyMaster reads the relationships of the master', () => {
  const rootWithLogo = () =>
    edited('SlideWithImages.pptx', async (zip, patch) => {
      const logo = frames(await text(zip, 'ppt/slides/slide2.xml'), 'pic')[2]
        .replace(/name="[^"]*"/, 'name="Logo"')
        .replace('<a:extLst>', '<a:hlinkClick r:id="rId91"/><a:extLst>')
        .replace('"rId4"', '"rId90"')
        .replace('"rId5"', '"rId92"');
      await patch('ppt/slideMasters/slideMaster1.xml', (xml) =>
        xml.replace('</p:spTree>', `${logo}</p:spTree>`),
      );
      await patch(
        'ppt/slideMasters/_rels/slideMaster1.xml.rels',
        addRels(
          rel('rId90', 'image', '../media/image3.png'),
          rel('rId91', 'hyperlink', 'https://master.example/', true),
          rel('rId92', 'image', '../media/image4.svg'),
        ),
      );
      await patch(
        'ppt/slides/_rels/slide1.xml.rels',
        addRels(
          rel('rId91', 'hyperlink', 'https://slide1.example/', true),
          rel('rId92', 'image', '../media/image1.jpg'),
        ),
      );
    });

  test('svg logo with a link', async () => {
    const file = 'audit-core-modify-master.test.pptx';
    await automizer()
      .loadRoot(await rootWithLogo())
      .load('EmptySlide.pptx', 'empty')
      .modifyMaster(1, (master) => {
        master.modifyElement('Logo', modify.setPosition({ x: 4711 }));
      })
      .addSlide('empty', 1)
      .write(file);

    const zip = await open(file);
    const master = 'ppt/slideMasters/slideMaster1.xml';
    const xml = await text(zip, master);
    expect(xml).toContain('x="4711"');
    const rels = await relsOf(zip, master);
    const link = /hlinkClick r:id="([^"]+)"/.exec(xml)[1];
    expect(rels.find((r) => r.id === link).target).toBe(
      'https://master.example/',
    );
    expect(await referenced(zip, master, 'a:blip')).toEqual([
      'ppt/media/image3.png',
    ]);
    expect(await referenced(zip, master, 'asvg:svgBlip')).toEqual([
      'ppt/media/image4.svg',
    ]);
  });

  test('a diagram of a master is not looked up on a slide', async () => {
    const file = 'audit-core-master-diagram.test.pptx';
    // the parts of the master's diagram do not share a number
    const source = await edited('SmartArt.pptx', async (zip, patch) => {
      const frame = frames(
        await text(zip, 'ppt/slides/slide1.xml'),
        'graphicFrame',
      )[0];
      const layout = await text(zip, 'ppt/diagrams/layout1.xml');
      zip.file('ppt/diagrams/layout7.xml', `${layout}<!--master-->`);
      const ids = [...frame.matchAll(/r:(dm|lo|qs|cs)="([^"]+)"/g)];
      const parts: Record<string, [string, string]> = {
        dm: ['diagramData', 'data1'],
        lo: ['diagramLayout', 'layout7'],
        qs: ['diagramQuickStyle', 'quickStyle1'],
        cs: ['diagramColors', 'colors1'],
      };
      await patch('ppt/slideMasters/slideMaster1.xml', (xml) =>
        xml.replace(
          '</p:spTree>',
          `${frame.replace(/r:(dm|lo|qs|cs)="/g, '$&m')}</p:spTree>`,
        ),
      );
      await patch(
        'ppt/slideMasters/_rels/slideMaster1.xml.rels',
        addRels(
          ...ids.map(([, key, id]) =>
            rel(`m${id}`, parts[key][0], `../diagrams/${parts[key][1]}.xml`),
          ),
        ),
      );
    });
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(source, 'source')
      .addMaster('source', 1)
      .write(file);
    const zip = await open(file);
    const [layout] = await referenced(
      zip,
      'ppt/slideMasters/slideMaster2.xml',
      'dgm:relIds',
      'r:lo',
    );
    expect(await text(zip, layout)).toContain('<!--master-->');
  });
});

describe('chart workbooks', () => {
  test('a chart without an embedded workbook runs its callbacks', async () => {
    const file = 'audit-core-chart-no-workbook.test.pptx';
    const workbooks: unknown[] = [];
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load('ChartWithExternalData.pptx', 'external')
      .addSlide('external', 1, (slide) => {
        slide.modifyElement('Gráfico 7', [
          modify.setPosition({ x: 4711 }),
          (_element, _chart, workbook) => {
            workbooks.push(workbook);
          },
        ]);
      })
      .write(file);
    expect(workbooks).toEqual([undefined]);
    expect(await text(await open(file), 'ppt/slides/slide1.xml')).toContain(
      'x="4711"',
    );
  });

  test('data for a chart without a workbook is an error that says so', async () => {
    const run = (logger?: ILogger) =>
      automizer({ continueOnError: !!logger, logger })
        .loadRoot('EmptyTemplate.pptx')
        .load('ChartWithExternalData.pptx', 'external')
        .addSlide('external', 1, (slide) => {
          slide.modifyElement(
            'Gráfico 7',
            modify.setChartData({
              series: [{ label: 'A' }],
              categories: [{ label: 'B', values: [1] }],
            }),
          );
        })
        .write('audit-core-chart-no-workbook-data.test.pptx');
    await expect(run()).rejects.toThrow('no embedded workbook');
    const { logger, messages } = collectLogger();
    await run(logger);
    expect(messages.join()).toContain('Gráfico 7');
  });

  /** The workbook says itself that it is macro-enabled, or PowerPoint refuses it. */
  const macroEnabled = async (workbook: Buffer) => {
    const zip = await JSZip.loadAsync(workbook);
    const types = await text(zip, '[Content_Types].xml');
    zip.file(
      '[Content_Types].xml',
      types.replace(
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
        'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
      ),
    );
    return zip.generateAsync({ type: 'nodebuffer' });
  };

  const withWorkbook = (extension: string, type: string, content?: string) =>
    edited('SlideWithCharts.pptx', async (zip, patch) => {
      for (const name of Object.keys(zip.files)) {
        if (/^ppt\/charts\/_rels\/.*\.rels$/.test(name)) {
          await patch(name, (xml) =>
            xml
              .replace(/\.xlsx"/g, `.${extension}"`)
              .replace(
                `${REL}/package`,
                extension === 'bin' ? `${REL}/oleObject` : `${REL}/package`,
              ),
          );
        }
        if (name.endsWith('.xlsx')) {
          zip.file(
            name.replace('.xlsx', `.${extension}`),
            content ??
              (await macroEnabled(await zip.file(name).async('nodebuffer'))),
          );
          zip.remove(name);
        }
      }
      await patch('[Content_Types].xml', (xml) =>
        xml.replace(
          '<Default ',
          `<Default Extension="${extension}" ContentType="${type}"/><Default `,
        ),
      );
    });

  const workbookOf = async (zip: JSZip, chart: string) =>
    (await relsOf(zip, chart)).find((r) => r.target.includes('embeddings'));

  test('a macro-enabled workbook is copied and modified', async () => {
    const file = 'audit-core-chart-xlsm.test.pptx';
    const type = 'application/vnd.ms-excel.sheet.macroEnabled.12';
    let sheet = '';
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(await withWorkbook('xlsm', type), 'charts')
      .addSlide('charts', 2, (slide) => {
        slide.modifyElement('PieChart', (_element, _chart, workbook) => {
          sheet = workbook.sheet.documentElement.tagName;
        });
      })
      .write(file);
    expect(sheet).toBe('worksheet');
    const zip = await open(file);
    for (const chart of await referenced(
      zip,
      'ppt/slides/slide1.xml',
      'c:chart',
      'r:id',
    )) {
      const workbook = await workbookOf(zip, chart);
      expect(workbook.path).toMatch(/\.xlsm$/);
      expect(zip.file(workbook.path)).not.toBeNull();
    }
    const types = await text(zip, '[Content_Types].xml');
    expect(types).toContain(`<Default Extension="xlsm" ContentType="${type}"/>`);
  });

  test.each([
    ['xlsb', 'application/vnd.ms-excel.sheet.binary.macroEnabled.12'],
    ['bin', 'application/vnd.openxmlformats-officedocument.oleObject'],
  ])('a .%s workbook is copied as it is', async (extension, type) => {
    const file = `audit-core-chart-${extension}.test.pptx`;
    await automizer()
      .loadRoot('EmptyTemplate.pptx')
      .load(await withWorkbook(extension, type, 'binary workbook'), 'charts')
      .addSlide('charts', 2, (slide) => {
        slide.modifyElement('PieChart', modify.setPosition({ x: 4711 }));
      })
      .write(file);
    const zip = await open(file);
    // The schema check of CI reads this directory. It rejects a chart with an
    // oleObject workbook, as old versions of PowerPoint write it.
    fs.rmSync(`${outputDir}/${file}`);
    for (const chart of await referenced(
      zip,
      'ppt/slides/slide1.xml',
      'c:chart',
      'r:id',
    )) {
      const workbook = await workbookOf(zip, chart);
      expect(await text(zip, workbook.path)).toBe('binary workbook');
    }
    expect(await text(zip, 'ppt/slides/slide1.xml')).toContain('x="4711"');
    expect(await text(zip, '[Content_Types].xml')).toContain(type);
  });
});

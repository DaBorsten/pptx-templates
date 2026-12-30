import fs from 'fs';
import path from 'path';
import vm from 'vm';
import { webcrypto } from 'crypto';
import JSZip from 'jszip';
import { build, Plugin } from 'esbuild';
import Automizer, {
  checkTemplate,
  countFlowPages,
  isSlideHidden,
  lintTemplate,
  modify,
  renderDeck,
} from '../src/index';
import { checkPptxInvariants } from './helpers/pptx-invariants';
import * as nodePlatform from '../src/platform';
import * as browserPlatform from '../src/platform/index.browser';

/**
 * renderDeck in the browser: the library bundled by esbuild for
 * `platform: 'browser'`, run where there is no Node (no process, Buffer,
 * require or __dirname), renders the same slides as in Node.
 *
 * The bundle is made from src/, with the `browser` field of package.json
 * applied to the source files: `./dist/x.js` → `./dist/x.browser.js`
 * becomes `src/x.ts` → `src/x.browser.ts`. `bun run check:browser`
 * bundles the built package itself.
 */

const root = path.resolve(__dirname, '..');
const templates = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;
const NO_FILES = 'file paths are not supported in the browser, pass the bytes';

const fontFiles = ['LiberationSans-Regular.ttf', 'LiberationSans-Bold.ttf'];
const png = fs.readFileSync(`${__dirname}/media/test.png`);

/** The `browser` field of package.json, applied to src/ instead of dist/. */
const browserFieldForSources = (): Plugin => {
  const { browser } = JSON.parse(
    fs.readFileSync(`${root}/package.json`, 'utf8'),
  ) as { browser: Record<string, string> };
  const replaced = new Map<string, string>();
  Object.entries(browser)
    .filter(([from]) => from.startsWith('./dist/'))
    .forEach(([from, to]) => {
      const source = (file: string) =>
        path.join(
          root,
          file.replace(/^\.\/dist\//, 'src/').replace(/\.js$/, '.ts'),
        );
      replaced.set(source(from), source(to));
    });
  return {
    name: 'browser-field-for-sources',
    setup(b) {
      b.onResolve({ filter: /^\./ }, async (args) => {
        if (args.pluginData === 'resolving') return undefined;
        const result = await b.resolve(args.path, {
          resolveDir: args.resolveDir,
          kind: args.kind,
          importer: args.importer,
          pluginData: 'resolving',
        });
        const target = replaced.get(result.path);
        return target ? { path: target } : result;
      });
    },
  };
};

let bundle: string;
let mapped: string[];

beforeAll(async () => {
  const result = await build({
    stdin: {
      contents:
        "export { default as Automizer, checkTemplate, modify, renderDeck, countFlowPages, isSlideHidden, lintTemplate } from './src/index';",
      resolveDir: root,
      loader: 'ts',
    },
    bundle: true,
    platform: 'browser',
    format: 'iife',
    globalName: 'PptxTemplates',
    write: false,
    metafile: true,
    // as in tsconfig.json: subclasses redeclare fields the base class sets
    tsconfigRaw: { compilerOptions: { useDefineForClassFields: false } },
    logLevel: 'silent',
    plugins: [browserFieldForSources()],
  });
  bundle = result.outputFiles[0].text;
  mapped = Object.keys(result.metafile.inputs);
}, 60000);

/**
 * A context with what browsers and Node have in common, nothing of Node's
 * own: a Node module or global the bundle still uses fails here.
 */
const browserContext = ({
  compressionStream = true,
  Inflate = DecompressionStream,
} = {}) => {
  const context = vm.createContext({
    // browsers since 2023; older ones get JSZip's packing
    ...(compressionStream
      ? { CompressionStream, DecompressionStream: Inflate }
      : {}),
    console,
    setTimeout,
    clearTimeout,
    setInterval,
    clearInterval,
    queueMicrotask,
    TextEncoder,
    TextDecoder,
    URL,
    atob,
    btoa,
    // as on a page served over plain HTTP: randomUUID only exists in
    // secure contexts
    crypto: {
      getRandomValues: <T extends ArrayBufferView>(array: T): T =>
        webcrypto.getRandomValues(array as never),
    },
  });
  vm.runInContext(
    'globalThis.self = globalThis; globalThis.window = globalThis;',
    context,
  );
  vm.runInContext(bundle, context);
  /** Bytes of the context's own realm, as a page would have them. */
  const U8 = vm.runInContext('Uint8Array', context) as Uint8ArrayConstructor;
  const parse = vm.runInContext('JSON.parse', context) as JSON['parse'];
  const api = vm.runInContext('PptxTemplates', context) as {
    Automizer: typeof Automizer;
    checkTemplate: typeof checkTemplate;
    modify: typeof modify;
    renderDeck: typeof renderDeck;
    countFlowPages: typeof countFlowPages;
    isSlideHidden: typeof isSlideHidden;
    lintTemplate: typeof lintTemplate;
  };
  return { api, bytes: (data: Uint8Array) => new U8(data), parse };
};

/**
 * Slide 1: three flow() columns, more entries than fit on one slide;
 * slide 2: IMAGE and conditions.
 */
const template = async (): Promise<Buffer> => {
  const file = 'browser-bundle-template.pptx';
  const text = (lines: string[]) =>
    lines.map((t) => ({ text: t, options: { breakLine: true } }));
  await new Automizer({
    templateDir: templates,
    outputDir,
    removeExistingSlides: true,
    verbosity: 0,
  })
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
            text([
              '{{FOR item IN flow(items)}}',
              '{{item.title}}',
              '{{item.text}}',
              '{{END-FOR}}',
            ]),
            {
              x,
              y: 1,
              w: 3.95,
              h: 6.2,
              fontSize: 11,
              fontFace: 'Liberation Sans',
              valign: 'top',
            },
          ),
        );
      });
    })
    .addSlide('empty', 1, (slide) => {
      slide.generate((s) => {
        s.addText(
          text([
            '{{IF vip}}VIP: {{name}}{{ELSE}}Guest{{END-IF}}',
            '{{IF items.length > 30}}long list{{END-IF}}',
            '{{IF !vip}}hidden{{END-IF}}',
          ]),
          {
            x: 0.5,
            y: 0.5,
            w: 8,
            h: 1,
            fontSize: 14,
            fontFace: 'Liberation Sans',
          },
        );
        s.addText('{{IMAGE logo}}', { x: 0.5, y: 2, w: 3, h: 3, fontSize: 12 });
      });
    })
    .write(file);
  return fs.readFileSync(`${outputDir}/${file}`);
};

const lorem =
  'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. ';
const data = {
  vip: true,
  name: 'Ada',
  items: Array.from({ length: 40 }, (_, i) => ({
    title: `${i + 1}. Entry`,
    text: lorem
      .repeat(2)
      .slice(0, 40 + ((i * 37) % 160))
      .trim(),
  })),
};

/** The text of slide XML: the content of all a:t, runs joined. */
const textOf = (xml: string): string =>
  [...xml.matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)]
    .map((m) => m[1])
    .join('');

/** The XML parts of a deck by name; the pictures as their size. */
const partsOf = async (pptx: Uint8Array): Promise<Map<string, string>> => {
  const zip = await JSZip.loadAsync(pptx);
  const parts = new Map<string, string>();
  // in zip order, folder entries included: the browser writes the same
  for (const name of Object.keys(zip.files)) {
    const file = zip.files[name];
    parts.set(
      name,
      file.dir
        ? 'folder'
        : /\.(xml|rels)$/.test(name)
          ? await file.async('string')
          : `${(await file.async('uint8array')).length} bytes`,
    );
  }
  return parts;
};

test('the bundle uses the browser builds and no Node module', () => {
  const sources = mapped.map((input) => input.replace(/\\/g, '/'));
  for (const file of [
    'src/platform/index.browser.ts',
    'src/extensions/template-render/zip-writer.browser.ts',
    'src/helper/archive/jszip-fast-read.browser.ts',
    'src/helper/generate/generate-pptxgenjs.browser.ts',
    'node_modules/path-browserify/index.js',
    'node_modules/buffer/index.js',
  ]) {
    expect(sources).toContain(file);
  }
  for (const file of [
    'src/platform/index.ts',
    'src/extensions/template-render/zip-writer.ts',
    'src/helper/archive/jszip-fast-read.ts',
    'src/helper/generate/generate-pptxgenjs.ts',
  ]) {
    expect(sources).not.toContain(file);
  }
  expect(sources.some((s) => s.includes('vendor/pptxgenjs'))).toBe(false);
});

test('renderDeck in the browser bundle renders the slides as in Node', async () => {
  const pptx = await template();
  const fonts = fontFiles.map((name) => ({
    name,
    data: fs.readFileSync(`${__dirname}/fonts/${name}`),
  }));
  const inNode = await renderDeck(
    pptx,
    { ...data, logo: png },
    { fonts, systemFonts: false, flowOverflow: 'error' },
  );

  const { api, bytes, parse } = browserContext();
  const input = bytes(pptx);
  const inBrowser = await api.renderDeck(
    input,
    { ...parse(JSON.stringify(data)), logo: bytes(png) },
    {
      fonts: fonts.map((f) => ({ name: f.name, data: bytes(f.data) })),
      systemFonts: false,
      flowOverflow: 'error',
    },
  );
  const browserPptx = Buffer.from(inBrowser);
  fs.writeFileSync(`${outputDir}/browser-bundle-render.pptx`, browserPptx);

  const node = await partsOf(inNode);
  const browser = await partsOf(browserPptx);
  expect([...browser.keys()]).toEqual([...node.keys()]);
  const slides = [...node.keys()].filter((n) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(n),
  );
  // flow() needed two slides, the IF/IMAGE slide follows
  expect(slides.length).toBe(3);
  for (const [name, content] of node) {
    expect({ name, content: browser.get(name) }).toEqual({ name, content });
  }
  const text = slides.map((name) => textOf(node.get(name)));
  expect(text[0]).toContain('Page 1 of 2');
  expect(text[1]).toContain('Page 2 of 2');
  expect(text[2]).toContain('VIP: Ada');
  expect(text[2]).toContain('long list');
  expect(text[2]).not.toContain('hidden');
  expect([...node.keys()].some((n) => /^ppt\/media\/.+\.png$/.test(n))).toBe(
    true,
  );

  // packed with CompressionStream: XML parts deflated, as in Node
  const zip = await JSZip.loadAsync(browserPptx);
  for (const name of Object.keys(zip.files).filter((n) => /\.xml$/.test(n))) {
    const magic = (
      zip.files[name] as unknown as {
        _data: { compression: { magic: string } };
      }
    )._data.compression.magic;
    expect({ name, magic }).toEqual({ name, magic: '\x08\x00' });
  }

  const report = await checkPptxInvariants(browserPptx);
  expect(report.errors).toEqual([]);

  // Reusing the layout must still measure the current list and fonts.
  const shorter = parse(JSON.stringify({ items: data.items.slice(0, 2) }));
  // The generated template keeps the root's numbering, starting at slide2.xml.
  const single = await api.renderDeck(input, shorter, {
    slides: [2],
    fonts: fonts.map((f) => ({ name: f.name, data: bytes(f.data) })),
  });
  const pages = [...(await partsOf(Buffer.from(single))).entries()].filter(
    ([name]) => /^ppt\/slides\/slide\d+\.xml$/.test(name),
  );
  expect(pages).toHaveLength(1);
  expect(textOf(pages[0][1])).toContain('Page 1 of 1');
  await expect(api.renderDeck(input, shorter, { slides: [2] })).rejects.toThrow(
    'no font to measure',
  );
}, 60000);

test('reusing a browser template respects edits, limits and parallel renders', async () => {
  const { api, bytes, parse } = browserContext();
  const source = await JSZip.loadAsync(
    fs.readFileSync(`${templates}/SlideWithImages.pptx`),
  );
  const part = 'ppt/slides/slide1.xml';
  const original = await source.file(part).async('string');
  const make = async (label: string) => {
    source.file(
      part,
      original.replace('<a:t>jpg</a:t>', `<a:t>${label} {{name}}</a:t>`),
    );
    return source.generateAsync({ type: 'nodebuffer', compression: 'STORE' });
  };
  const input = bytes(await make('Hello'));
  const render = async (name: string) => {
    const result = await api.renderDeck(
      input,
      parse(JSON.stringify({ name })),
      { slides: [1] },
    );
    const zip = await JSZip.loadAsync(Buffer.from(result), {
      checkCRC32: true,
    });
    return textOf(await zip.file('ppt/slides/slide3.xml').async('string'));
  };
  expect(await render('Ada')).toContain('Hello Ada');
  await expect(
    api.renderDeck(input, {}, { limits: { entries: 1 } }),
  ).rejects.toThrow(/limits.entries/);
  const [a, b] = await Promise.all([render('Éva'), render('Bob')]);
  expect(a).toContain('Hello Éva');
  expect(b).toContain('Hello Bob');
  expect(await render('Ada')).toContain('Hello Ada');

  // Same backing store and length, new template.
  const edited = await make('Salut');
  expect(edited.length).toBe(input.length);
  input.set(edited);
  expect(await render('Ada')).toContain('Salut Ada');
}, 60000);

test('a cached browser template is checked again for untrusted content', async () => {
  const { api, bytes } = browserContext();
  const source = await JSZip.loadAsync(
    fs.readFileSync(`${templates}/EmptySlide.pptx`),
  );
  source.file('ppt/vbaProject.bin', 'macro');
  const input = bytes(
    await source.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }),
  );
  await api.renderDeck(input, {});
  await expect(
    api.renderDeck(input, {}, { untrustedTemplate: true }),
  ).rejects.toThrow(/macros/);
}, 60000);

test('the browser keeps no template that is rejected or has much XML', async () => {
  let inflated = 0;
  class Inflate extends DecompressionStream {
    constructor(format: ConstructorParameters<typeof DecompressionStream>[0]) {
      super(format);
      inflated++;
    }
  }
  const { api, bytes } = browserContext({ Inflate });
  /** Parts inflated by a second render of the same buffer. */
  const again = async (
    change: (zip: JSZip) => void,
    options: Parameters<typeof renderDeck>[2] = {},
  ) => {
    const zip = await JSZip.loadAsync(
      fs.readFileSync(`${templates}/EmptySlide.pptx`),
    );
    change(zip);
    const input = bytes(
      await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }),
    );
    const render = () =>
      api.renderDeck(input, {}, options).catch((error: Error) => error.message);
    const first = await render();
    inflated = 0;
    expect(typeof (await render())).toBe(typeof first);
    return { parts: inflated, rejected: typeof first === 'string' };
  };
  expect(await again(() => undefined)).toEqual({ parts: 0, rejected: false });

  const rejected = await again(
    (zip) => void zip.file('ppt/vbaProject.bin', 'macro'),
    { untrustedTemplate: true },
  );
  expect(rejected.rejected).toBe(true);
  expect(rejected.parts).toBeGreaterThan(0);

  const large = await again((zip) => {
    for (let i = 0; i < 5; i++) {
      zip.file(`ppt/extra${i}.xml`, `<a>${' '.repeat(1000 * 1000)}</a>`);
    }
  });
  expect(large.rejected).toBe(false);
  expect(large.parts).toBeGreaterThan(0);
}, 60000);

test('without native compression streams, JSZip packs the same parts', async () => {
  const pptx = await template();
  const fonts = fontFiles.map((name) => ({
    name,
    data: fs.readFileSync(`${__dirname}/fonts/${name}`),
  }));
  const render = async (compressionStream: boolean) => {
    const { api, bytes, parse } = browserContext({ compressionStream });
    return partsOf(
      await api.renderDeck(
        bytes(pptx),
        { ...parse(JSON.stringify(data)), logo: bytes(png) },
        {
          fonts: fonts.map((f) => ({ name: f.name, data: bytes(f.data) })),
          systemFonts: false,
        },
      ),
    );
  };
  expect(await render(false)).toEqual(await render(true));
}, 60000);

test('countFlowPages, isSlideHidden and lintTemplate in the browser bundle', async () => {
  const pptx = await template();
  const fonts = fontFiles.map((name) => ({
    name,
    data: fs.readFileSync(`${__dirname}/fonts/${name}`),
  }));
  const { api, bytes, parse } = browserContext();
  const browserFonts = fonts.map((f) => ({
    name: f.name,
    data: bytes(f.data),
  }));
  const options = { systemFonts: false };
  expect(
    await api.countFlowPages(bytes(pptx), 1, parse(JSON.stringify(data)), {
      ...options,
      fonts: browserFonts,
    }),
  ).toBe(await countFlowPages(pptx, 1, data, { ...options, fonts }));
  expect(await api.isSlideHidden(bytes(pptx), 2, parse('{}'))).toBe(false);
  const lint = await api.lintTemplate(bytes(pptx));
  expect(JSON.parse(JSON.stringify(lint))).toEqual(
    JSON.parse(JSON.stringify(await lintTemplate(pptx))),
  );
}, 60000);

test('file paths are refused in the browser bundle', async () => {
  const { api, bytes } = browserContext();
  await expect(api.renderDeck('deck.pptx', {})).rejects.toThrow(NO_FILES);
  const pptx = bytes(await template());
  await expect(
    api.renderDeck(pptx, { items: data.items }, { fonts: ['fonts/'] }),
  ).rejects.toThrow(NO_FILES);
  const fonts = fontFiles.map((name) => ({
    name,
    data: bytes(fs.readFileSync(`${__dirname}/fonts/${name}`)),
  }));
  await expect(
    api.renderDeck(
      pptx,
      { ...data, logo: 'logo.png' },
      { fonts, imageRoot: 'images' },
    ),
  ).rejects.toThrow(NO_FILES);
  // no system fonts to fall back on
  await expect(api.renderDeck(pptx, data)).rejects.toThrow(
    'no font to measure "Liberation Sans" with. Pass the fonts as bytes',
  );
}, 60000);

test('both platform builds have the same exports', () => {
  // typechecked: the browser build can stand in for the Node build
  const same: typeof nodePlatform = browserPlatform;
  expect(Object.keys(same).sort()).toEqual(Object.keys(nodePlatform).sort());
  expect(browserPlatform.isBrowser).toBe(true);
  expect(() => browserPlatform.readFileSync('x')).toThrow(NO_FILES);
  expect(browserPlatform.homedir()).toBe('');
});

test('the SHA-1 of the browser build is SHA-1', () => {
  const inputs: (string | Uint8Array)[] = [
    '',
    'abc',
    'ä€😀 <xml/>',
    'x'.repeat(55),
    'x'.repeat(56),
    'x'.repeat(64),
    new Uint8Array(1000).map((_, i) => i * 7),
  ];
  for (const input of inputs) {
    expect(browserPlatform.sha1(input)).toBe(nodePlatform.sha1(input));
  }
  expect(browserPlatform.sha1('abc')).toBe(
    'a9993e364706816aba3e25717850c26c9cd0d89d',
  );
});

test('the browser randomUUID works without crypto.randomUUID', () => {
  const original = globalThis.crypto.randomUUID;
  Object.defineProperty(globalThis.crypto, 'randomUUID', {
    value: undefined,
    configurable: true,
  });
  try {
    const ids = new Set(
      Array.from({ length: 100 }, browserPlatform.randomUUID),
    );
    expect(ids.size).toBe(100);
    for (const id of ids) {
      expect(id).toMatch(
        /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/,
      );
    }
  } finally {
    Object.defineProperty(globalThis.crypto, 'randomUUID', {
      value: original,
      configurable: true,
    });
  }
});

test('the browser async context keeps its value until the promise settles', async () => {
  const context = browserPlatform.createAsyncContext<string>();
  const seen: (string | undefined)[] = [];
  await context.run('outer', async () => {
    seen.push(context.getStore());
    await new Promise((resolve) => setTimeout(resolve, 1));
    seen.push(context.getStore());
    context.run('inner', () => seen.push(context.getStore()));
    seen.push(context.getStore());
  });
  seen.push(context.getStore());
  expect(seen).toEqual(['outer', 'outer', 'inner', 'outer', undefined]);
});

test('a render sees no link schemes of an Automizer running at the same time', async () => {
  const { api, bytes } = browserContext();
  const read = (name: string) =>
    bytes(fs.readFileSync(`${templates}/${name}`)) as Buffer;
  const url = 'file://server.invalid/a.pdf';
  /** Writes a link to `url`; `during` runs while its slide is written. */
  const write = (schemes?: string[], during?: () => Promise<unknown>) =>
    new api.Automizer({ allowedLinkSchemes: schemes, verbosity: 0 })
      .loadRoot(read('RootTemplate.pptx'))
      .load(read('EmptySlide.pptx'), 'empty')
      .addSlide('empty', 1, (slide) => {
        if (during) slide.modify(async () => void (await during()));
        slide.modifyElement('Textfeld 3', [api.modify.addHyperlink(url)]);
      })
      .getJSZip();
  const zip = await JSZip.loadAsync(read('SlideWithLink.pptx'));
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  zip.file(
    rels,
    (await zip.file(rels).async('string')).replace(
      '</Relationships>',
      `<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${url}" TargetMode="External"/></Relationships>`,
    ),
  );
  const linked = bytes(await zip.generateAsync({ type: 'uint8array' }));

  const refused = /"file" is not allowed/;
  // the other run has its schemes back afterwards: write() resolves
  await write(['file'], async () => {
    await expect(write()).rejects.toThrow(refused);
    await expect(write(['ms-excel'])).rejects.toThrow(refused);
    expect(await api.checkTemplate(linked)).toEqual([
      expect.objectContaining({ feature: 'links' }),
    ]);
    // an Automizer inside with the same schemes, or without such a link
    await write(['file']);
    await new api.Automizer({ verbosity: 0 })
      .loadRoot(read('RootTemplate.pptx'))
      .getJSZip();
  });
  await expect(write()).rejects.toThrow(refused);
});

test('the browser reads an ArrayBuffer of an iframe and repairs a wrong CRC', async () => {
  const pptx = fs.readFileSync(`${templates}/SlideWithImages.pptx`);
  const part = 'ppt/media/image1.jpg';
  for (const [signature, header, crc] of [
    [0x04034b50, 30, 14],
    [0x02014b50, 46, 16],
  ]) {
    let at = pptx.indexOf(part);
    while (pptx.readUInt32LE(at - header) !== signature) {
      at = pptx.indexOf(part, at + 1);
    }
    pptx.writeUInt32LE(0xdeadbeef, at - header + crc);
  }
  for (const compressionStream of [true, false]) {
    const { api } = browserContext({ compressionStream });
    // this realm's ArrayBuffer is a foreign one for the bundle
    const own = new Uint8Array(pptx).buffer;
    const output = await api.renderDeck(own, {});
    await expect(
      JSZip.loadAsync(Buffer.from(output), { checkCRC32: true }),
    ).resolves.toBeDefined();
  }
});

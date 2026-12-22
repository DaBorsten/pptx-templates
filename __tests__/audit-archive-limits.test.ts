import { Buffer } from 'buffer';
import fs from 'fs';
import os from 'os';
import path from 'path';
import zlib from 'zlib';
import JSZip from 'jszip';
import Automizer, {
  checkTemplate,
  lintTemplate,
  renderDeck,
} from '../src/index';
import * as nodeRead from '../src/helper/archive/jszip-fast-read';
import * as browserRead from '../src/helper/archive/jszip-fast-read.browser';
import { packPptx } from '../src/extensions/template-render/zip-pack';

const templates = path.join(__dirname, 'pptx-templates');
const read = (name: string) => fs.readFileSync(path.join(templates, name));
const pack = (zip: JSZip) =>
  zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
const NOTES = 'ppt/notesSlides/notesSlide1.xml';

/** A deck whose notes part has another name, and `xml` as its content. */
const renamedNotes = async (extension: string, xml: string) => {
  const zip = await JSZip.loadAsync(read('SlideWithNotes.pptx'));
  const name = NOTES.replace('.xml', `.${extension}`);
  zip.remove(NOTES);
  zip.file(name, xml);
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  zip.file(
    rels,
    (await zip.file(rels).async('string')).replace(
      '../notesSlides/notesSlide1.xml',
      `/${name}`,
    ),
  );
  return pack(zip);
};

const limits = { xmlPartSize: 200_000 };
const NOTES_XML = `<p:notes xmlns:p="p" xmlns:a="a"><a:t>hide</a:t>${'<a:x/>'.repeat(50_000)}</p:notes>`;

test.each(['dat', 'png', 'svg', 'PNG'])(
  'XML in a .%s part counts for the XML limits',
  async (extension) => {
    const pptx = await renamedNotes(extension, NOTES_XML);
    const error = /notesSlide1\.\w+: \d+ bytes of XML, more than/;
    await expect(renderDeck(pptx, {}, { limits })).rejects.toThrow(error);
    await expect(checkTemplate(pptx, { limits })).rejects.toThrow(error);
  },
);

test('leading white space does not hide XML from the limits', async () => {
  const pptx = await renamedNotes('dat', ' '.repeat(100_000) + NOTES_XML);
  await expect(renderDeck(pptx, {}, { limits })).rejects.toThrow(
    /bytes of XML, more than/,
  );
});

test('empty deflate blocks do not hide XML from the limits', async () => {
  const zip = await JSZip.loadAsync(await renamedNotes('dat', NOTES_XML));
  const data = (
    zip.file(NOTES.replace('.xml', '.dat')) as unknown as {
      _data: { compressedContent: Uint8Array; compressedSize: number };
    }
  )._data;
  const empty = Buffer.from([0, 0, 0, 0xff, 0xff]);
  data.compressedContent = Buffer.concat([
    ...Array(200).fill(empty),
    data.compressedContent,
  ]);
  data.compressedSize = data.compressedContent.length;
  const pptx = await zip.generateAsync({ type: 'nodebuffer' });
  await expect(renderDeck(pptx, {}, { limits })).rejects.toThrow(
    /bytes of XML, more than/,
  );
});

// Deflate hands out as many bytes as the first block has: a part of a BOM or
// of a UTF-16 character must not pass as "no XML".
describe.each([
  ['Node', nodeRead.readPrefix],
  ['the browser', browserRead.readPrefix],
])('XML behind a split start (%s)', (_, readPrefix) => {
  afterEach(() => jest.restoreAllMocks());

  test.each([
    ['UTF-8 BOM, 1 byte', '\ufeff', 'utf-8', 1],
    ['UTF-8 BOM, 2 bytes', '\ufeff', 'utf-8', 2],
    ['UTF-16 LE BOM', '\ufeff', 'utf-16le', 1],
    ['UTF-16 LE BOM and half a space', '\ufeff ', 'utf-16le', 3],
    ['UTF-16 BE BOM', '\ufeff', 'utf-16be', 1],
    ['UTF-16 BE BOM and half a space', '\ufeff ', 'utf-16be', 3],
    ['half a UTF-16 BE space', ' ', 'utf-16be', 1],
  ])('%s', async (_name, start, encoding, split) => {
    jest.spyOn(nodeRead, 'readPrefix').mockImplementation(readPrefix);
    const xml = `${start}<p:notes xmlns:p="p" xmlns:a="a"><a:hlinkClick action="ppaction://program?cmd.exe"/></p:notes>`;
    let bytes = Buffer.from(xml, encoding === 'utf-8' ? 'utf-8' : 'utf-16le');
    if (encoding === 'utf-16be') bytes = bytes.swap16();
    const zip = await JSZip.loadAsync(await renamedNotes('dat', 'x'));
    const name = NOTES.replace('.xml', '.dat');
    zip.file(name, bytes);
    const loaded = await JSZip.loadAsync(await pack(zip));
    const data = (
      loaded.file(name) as unknown as {
        _data: { compressedContent: Uint8Array; compressedSize: number };
      }
    )._data;
    const stored = (part: Buffer) => {
      const header = Buffer.alloc(5);
      header.writeUInt16LE(part.length, 1);
      header.writeUInt16LE(~part.length & 0xffff, 3);
      return Buffer.concat([header, part]);
    };
    data.compressedContent = Buffer.concat([
      stored(bytes.subarray(0, split)),
      // more than one input chunk of JSZip
      ...Array(8000).fill(stored(Buffer.alloc(0))),
      zlib.deflateRawSync(bytes.subarray(split)),
    ]);
    data.compressedSize = data.compressedContent.length;
    const pptx = await loaded.generateAsync({ type: 'nodebuffer' });
    if (start === ' ') {
      // UTF-16 without a byte order mark is refused
      await expect(checkTemplate(pptx)).rejects.toThrow(/encoding/);
      return;
    }
    expect((await checkTemplate(pptx)).map((finding) => finding.feature)).toContain(
      'actions',
    );
  });
});

test('readPrefix does not stop at a single byte', async () => {
  const jpeg = Buffer.concat([Buffer.from('ffd8ffe0', 'hex'), Buffer.alloc(99)]);
  const zip = await JSZip.loadAsync(
    await pack(new JSZip().file('a.jpg', jpeg)),
  );
  const data = (
    zip.file('a.jpg') as unknown as { _data: { compressedContent: Uint8Array } }
  )._data;
  const block = (part: Buffer) =>
    Buffer.concat([Buffer.from([0, part.length, 0, 255 - part.length, 255]), part]);
  data.compressedContent = Buffer.concat([
    block(jpeg.subarray(0, 1)),
    ...Array(20).fill(block(Buffer.alloc(0))),
    zlib.deflateRawSync(jpeg.subarray(1)),
  ]);
  const prefix = await nodeRead.readPrefix(zip.file('a.jpg'));
  expect(prefix.length).toBeGreaterThanOrEqual(4);
});

test('a part that does not start as XML is not parsed as XML', async () => {
  // xmldom skips text before the root element
  const pptx = await renamedNotes('dat', `x${NOTES_XML}`);
  await expect(renderDeck(pptx, {}, { limits })).rejects.toThrow(
    /notesSlide1\.dat: not XML/,
  );
});

test.each(['jszip', 'fs'] as const)(
  'Automizer (%s) applies the XML limits to a layout with another name',
  async (mode) => {
    const zip = await JSZip.loadAsync(read('SlideWithNotes.pptx'));
    zip.file('ppt/slideLayouts/slideLayout99.dat', NOTES_XML);
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'limits-'));
    const file = path.join(dir, 'deck.pptx');
    fs.writeFileSync(file, await pack(zip));
    try {
      const pres = new Automizer({
        limits,
        ...(mode === 'fs' ? { archiveType: { mode, baseDir: dir } } : {}),
      }).loadRoot(file);
      await expect(pres.getJSZip()).rejects.toThrow(/slideLayout99\.dat/);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  },
);

test('pictures, media and embedded files do not count as XML', async () => {
  const zip = await JSZip.loadAsync(read('SlideWithNotes.pptx'));
  const starts: Record<string, string> = {
    'a.png': '\x89PNG\r\n',
    'a.jpeg': '\xff\xd8\xff',
    'a.wmf': '\xd7\xcd\xc6\x9a',
    'a.emf': '\x01\x00\x00\x00',
    'a.wdp': 'II\xbc\x01',
    'a.mp4': '\x00\x00\x00\x3cftypisom',
    'a.mp3': '\xff\xfb\x90',
    'a.xlsx': 'PK\x03\x04',
    'a.bin': '\xd0\xcf\x11\xe0',
    // the size of an EOT font comes first
    'a.fntdata': '\x3c\x9a\x01\x00',
    'zeros.bin': '\x00',
  };
  for (const [name, start] of Object.entries(starts)) {
    zip.file(
      `ppt/media/${name}`,
      Buffer.concat([Buffer.from(start, 'latin1'), Buffer.alloc(300_000)]),
    );
  }
  const pptx = await pack(zip);
  expect(await checkTemplate(pptx, { limits })).toEqual([]);
  await expect(
    renderDeck(pptx, {}, { limits, untrustedTemplate: true }),
  ).resolves.toBeInstanceOf(Buffer);
});

test.each([
  ['Node', nodeRead],
  ['the browser', browserRead],
])('readPrefix in %s returns the start of a part', async (_, module) => {
  for (const compression of ['STORE', 'DEFLATE'] as const) {
    const content = await new JSZip()
      .file('a.dat', '<a>€</a>'.repeat(50_000))
      .generateAsync({ type: 'nodebuffer', compression });
    const zip = await JSZip.loadAsync(content);
    const prefix = await module.readPrefix(zip.file('a.dat'));
    expect(Buffer.from(prefix).toString('latin1')).toMatch(/^<a>/);
  }
  const written = new JSZip().file('a.dat', 'x').file('a.dat');
  expect(await module.readPrefix(written)).toBeUndefined();
});

// ── Central directory ───────────────────────────────────────────────────

type Forged = { names: number[]; entries: { header: number }[] };

/** A zip of empty parts: local headers with names of a length, entries. */
const forge = ({ names, entries }: Forged): Buffer => {
  const chunks: Buffer[] = [];
  const offsets: number[] = [];
  let at = 0;
  for (const [index, length] of names.entries()) {
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(length, 26);
    const name = Buffer.from(String(index).padStart(length, 'a'));
    chunks.push(local, name);
    offsets.push(at);
    at += 30 + length;
  }
  const directory = entries.map(({ header }) => {
    const central = Buffer.alloc(47, 'a');
    central.fill(0, 0, 46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(1, 28);
    central.writeUInt32LE(offsets[header], 42);
    return central;
  });
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(entries.length * 47, 12);
  end.writeUInt32LE(at, 16);
  return Buffer.concat([...chunks, ...directory, end]);
};

describe('central directory', () => {
  let loaded: jest.SpyInstance;
  beforeEach(() => (loaded = jest.spyOn(JSZip.prototype, 'loadAsync')));
  afterEach(() => loaded.mockRestore());

  const refused = async (content: Buffer, error: RegExp, options = {}) => {
    await expect(checkTemplate(content, options)).rejects.toThrow(error);
    await expect(lintTemplate(content, options)).rejects.toThrow(error);
    await expect(renderDeck(content, {}, options)).rejects.toThrow(error);
    await expect(
      new Automizer(options).loadRoot(content).getJSZip(),
    ).rejects.toThrow(error);
    // JSZip would copy every name first
    expect(loaded).not.toHaveBeenCalled();
  };

  test('entries sharing a local header are refused before loading', async () => {
    const entries = Array(200).fill({ header: 0 });
    await refused(forge({ names: [65535], entries }), /share.* header/);
  });

  test('names of more than 16 MB in all are refused', async () => {
    const count = 300;
    const content = forge({
      names: Array(count).fill(65535),
      entries: Array.from({ length: count }, (_, header) => ({ header })),
    });
    await refused(content, /names/);
  });

  test('the entries are counted before loading', async () => {
    const content = forge({
      names: Array(20).fill(5),
      entries: Array.from({ length: 20 }, (_, header) => ({ header })),
    });
    const options = { limits: { entries: 19 } };
    await refused(
      content,
      /20 zip entries, more than limits\.entries/,
      options,
    );
    // with data before the zip, and a comment after it
    const comment = Buffer.from('comment');
    const commented = Buffer.concat([Buffer.from('MZ data'), content, comment]);
    commented.writeUInt16LE(comment.length, 7 + content.length - 2);
    await refused(commented, /20 zip entries/, options);
  });

  test('ZIP64, prepended data, comments and all input types still load', async () => {
    const plain = read('SlideWithNotes.pptx');
    const expected = Object.keys((await JSZip.loadAsync(plain)).files).length;
    const eocd = plain.lastIndexOf(Buffer.from([0x50, 0x4b, 5, 6]));
    const count = plain.readUInt16LE(eocd + 10);
    const size = plain.readUInt32LE(eocd + 12);
    const offset = plain.readUInt32LE(eocd + 16);
    const record = Buffer.alloc(56);
    record.writeUInt32LE(0x06064b50, 0);
    record.writeUInt32LE(44, 4);
    record.writeUInt32LE(count, 24);
    record.writeUInt32LE(count, 32);
    record.writeUInt32LE(size, 40);
    record.writeUInt32LE(offset, 48);
    const locator = Buffer.alloc(20);
    locator.writeUInt32LE(0x07064b50, 0);
    locator.writeUInt32LE(eocd, 8);
    locator.writeUInt32LE(1, 16);
    const end = Buffer.from(plain.subarray(eocd, eocd + 22));
    end.fill(0xff, 8, 20);
    end.writeUInt16LE(0, 20);
    const zip64 = Buffer.concat([
      plain.subarray(0, eocd),
      record,
      locator,
      end,
    ]);
    const prefixed = Buffer.concat([Buffer.from('MZ data'), plain]);
    const commented = await (
      await JSZip.loadAsync(plain)
    ).generateAsync({ type: 'nodebuffer', comment: 'a comment' });
    const bytes = new Uint8Array(plain);
    for (const input of [zip64, prefixed, commented, bytes, bytes.buffer]) {
      expect(await checkTemplate(input)).toEqual([]);
      await expect(
        checkTemplate(input, { limits: { entries: 10 } }),
      ).rejects.toThrow(`${expected} zip entries`);
    }
  });
});

test('packPptx refuses more parts than a zip without ZIP64 can hold', async () => {
  const zip = new JSZip();
  for (let i = 0; i < 65_536; i++) {
    zip.files[`p${i}`] = { name: `p${i}`, dir: false } as JSZip.JSZipObject;
  }
  await expect(packPptx(zip, async (part) => part)).rejects.toThrow(
    /65536 parts.*65535/,
  );
});

test('every test deck still loads with the default limits', async () => {
  for (const name of fs.readdirSync(templates)) {
    if (!name.endsWith('.pptx')) continue;
    await expect(checkTemplate(read(name))).resolves.toBeInstanceOf(Array);
  }
});

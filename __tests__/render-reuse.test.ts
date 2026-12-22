import fs from 'fs';
import JSZip from 'jszip';
import { renderDeck } from '../src/index';
import { bytesEqual, equalWords } from '../src/extensions/bytes';
import {
  crc32Table,
  packPptx,
} from '../src/extensions/template-render/zip-pack';
import { deflateRaw } from '../src/extensions/template-render/zip-writer';
import { cachedTemplate } from '../src/extensions/template-render/template-cache';
import { readFastAsync } from '../src/helper/archive/jszip-fast-read';
import ArchiveJszip from '../src/helper/archive/archive-jszip';
import { XmlRelationshipHelper } from '../src/helper/xml-relationship-helper';
import { XmlHelper } from '../src/helper/xml-helper';
import * as platform from '../src/platform';

/*
 * What renderDeck reuses between renders of one template (compressed
 * parts, relationships, checksums, masters) must never change a result:
 * every render gives the parts a render without anything kept gives.
 */
const templates = `${__dirname}/pptx-templates`;
const read = (name: string) => fs.readFileSync(`${templates}/${name}.pptx`);

/**
 * The contents of a zip's entries in order, by name. XML as text with LF:
 * a master kept as loaded has PowerPoint's CRLF after the declaration.
 */
const entries = async (pptx: Buffer) => {
  const zip = await JSZip.loadAsync(pptx, { checkCRC32: true });
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir);
  return Promise.all(
    names.map(async (name) => [
      name,
      /\.(xml|rels)$/.test(name)
        ? (await zip.file(name).async('string')).replace(/\r\n/g, '\n')
        : await zip.file(name).async('base64'),
    ]),
  );
};

/** The same bytes with a zip comment: a template never seen before. */
const unseen = (pptx: Buffer, comment: string): Buffer => {
  const copy = Buffer.concat([pptx, Buffer.from(comment)]);
  copy.writeUInt16LE(comment.length, pptx.length - 2);
  return copy;
};

/** The compressed bytes of an entry, as the zip holds them. */
const raw = (zip: JSZip, name: string): Uint8Array =>
  (zip.files[name] as unknown as { _data: { compressedContent: Uint8Array } })
    ._data.compressedContent;

test('equalWords compares bytes at any offset and length', () => {
  const pool = Buffer.alloc(300);
  for (let i = 0; i < pool.length; i++) pool[i] = (i * 7) & 0xff;
  for (const length of [0, 1, 3, 63, 64, 65, 130, 200]) {
    for (const a of [0, 1, 2, 3]) {
      for (const b of [0, 1, 2, 3]) {
        const x = Buffer.from(pool.subarray(a, a + length));
        const left = new Uint8Array(400).subarray(a, a + length);
        const right = new Uint8Array(400).subarray(b, b + length);
        left.set(x);
        right.set(x);
        expect(equalWords(left, right)).toBe(true);
        for (const at of [0, length >> 1, length - 1]) {
          if (at < 0 || at >= length) continue;
          right[at] ^= 1;
          expect(equalWords(left, right)).toBe(false);
          expect(bytesEqual(left, right)).toBe(false);
          right[at] ^= 1;
        }
      }
    }
  }
  expect(equalWords(new Uint8Array(64), new Uint8Array(65))).toBe(false);
});

test('crc32Table gives the CRC-32 of zlib', () => {
  // bit by bit, as the zip format defines it
  const crc32 = (data: Uint8Array) => {
    let crc = 0xffffffff;
    for (const byte of data) {
      crc ^= byte;
      for (let k = 0; k < 8; k++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
    }
    return (crc ^ 0xffffffff) >>> 0;
  };
  expect(crc32(Buffer.from('123456789'))).toBe(0xcbf43926);
  const data = Buffer.from(
    Array.from({ length: 2000 }, (_, i) => (i * 31 + (i >> 3)) & 0xff),
  );
  for (const start of [0, 1, 5]) {
    for (const length of [0, 1, 7, 8, 9, 15, 16, 17, 100, 1990]) {
      const part = data.subarray(start, start + length);
      expect(crc32Table(part)).toBe(crc32(part));
    }
  }
});

test('a part with the bytes of a template part read before takes its compressed bytes', async () => {
  const template = (await cachedTemplate(read('SlideWithCharts')))!.zip;
  const chart = 'ppt/charts/chart1.xml';
  const style = 'ppt/charts/style1.xml';
  const chartBytes = (await readFastAsync(
    template.file(chart),
    'nodebuffer',
  )) as Buffer;
  const output = new JSZip();
  output.file('ppt/charts/chart9.xml', Buffer.from(chartBytes));
  // same bytes, but its template part was never unpacked
  output.file(
    'ppt/charts/style9.xml',
    await template.file(style).async('nodebuffer'),
  );
  const packed = await JSZip.loadAsync(
    await packPptx(output, deflateRaw, crc32Table, template),
    { checkCRC32: true },
  );
  expect(Buffer.from(raw(packed, 'ppt/charts/chart9.xml'))).toEqual(
    Buffer.from(raw(template, chart)),
  );
  expect(await packed.file('ppt/charts/chart9.xml').async('nodebuffer')).toEqual(
    chartBytes,
  );
  expect(await packed.file('ppt/charts/style9.xml').async('string')).toBe(
    await template.file(style).async('string'),
  );
});

test('every way to pass a template renders the same parts', async () => {
  for (const name of ['SlideWithCharts', 'SlideWithImages', 'TemplateLogic']) {
    const template = read(name);
    const data = {
      kunde: { name: 'Ada', vip: true },
      produkte: [{ name: 'Äpfel', menge: 3, preis: 1.5 }],
      themen: ['Obst'],
      anhaenge: [],
    };
    const options = { additionalJsContext: { euro: (n: number) => `${n} €` } };
    const expected = await entries(
      await renderDeck(unseen(template, name + '1'), data, options),
    );
    const kept = Buffer.from(template);
    for (const input of [kept, kept, Buffer.from(kept), unseen(kept, 'x')]) {
      expect(await entries(await renderDeck(input, data, options))).toEqual(
        expected,
      );
    }
  }
});

test('masters with layout IDs out of order are fixed on every render', async () => {
  const zip = await JSZip.loadAsync(read('SlideMasters'));
  const master = 'ppt/slideMasters/slideMaster1.xml';
  const xml = await zip.file(master).async('string');
  zip.file(master, xml.replace(/(<p:sldLayoutId\b[^>]*\bid=")\d+/g, '$1' + 5));
  const template = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
  });
  const ids = async (pptx: Buffer) =>
    [
      ...(
        await (await JSZip.loadAsync(pptx)).file(master).async('string')
      ).matchAll(/<p:sldLayoutId\b[^>]*\bid="(\d+)"/g),
    ].map((m) => Number(m[1]));
  for (let i = 0; i < 3; i++) {
    const found = await ids(await renderDeck(template, {}));
    expect(new Set(found).size).toBe(found.length);
    expect(found[0]).toBeGreaterThan(2147483648);
    expect(found).toEqual(found.map((_, k) => found[0] + k));
  }
  // in order already, and written back as read: left as it is
  const ordered = await zip.generateAsync({ type: 'nodebuffer' });
  const text = (pptx: Buffer) =>
    JSZip.loadAsync(pptx).then((z) => z.file(master).async('string'));
  const fixed = await text(await renderDeck(template, {}));
  const kept = await JSZip.loadAsync(ordered);
  kept.file(master, fixed);
  const inOrder = await kept.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
  });
  for (let i = 0; i < 3; i++) {
    expect(await text(await renderDeck(inOrder, {}))).toBe(fixed);
  }
});

test('a master saved by PowerPoint, in order already, keeps its bytes', async () => {
  const template = Buffer.from(read('EmptyTemplate'));
  const master = 'ppt/slideMasters/slideMaster1.xml';
  const zip = await JSZip.loadAsync(template);
  expect(await zip.file(master).async('string')).toContain('\r\n');
  await renderDeck(template, {});
  for (let i = 0; i < 2; i++) {
    const output = await JSZip.loadAsync(await renderDeck(template, {}), {
      checkCRC32: true,
    });
    expect(Buffer.from(raw(output, master))).toEqual(
      Buffer.from(raw(zip, master)),
    );
  }
});

test('relationship lookups see relationships added since', async () => {
  const archive = new ArchiveJszip(read('SlideWithImages'), { mode: 'jszip' });
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  const targets = () =>
    XmlRelationshipHelper.getRelationshipItems(archive, rels, (el, list) =>
      list.push({ rId: el.getAttribute('Id') } as never),
    );
  const before = await targets();
  expect(await targets()).toEqual(before);
  const xml = await XmlHelper.getXmlFromArchive(archive, rels);
  const relation = xml.createElement('Relationship');
  relation.setAttribute('Id', 'rId99');
  xml.documentElement.appendChild(relation);
  expect((await targets()).map((t) => t.rId)).toEqual([
    ...before.map((t) => t.rId),
    'rId99',
  ]);
});

test('the pictures of a kept template are hashed once', async () => {
  const template = Buffer.from(read('SlideWithImages'));
  const first = await renderDeck(template, {});
  const sha1 = jest.spyOn(platform, 'sha1');
  try {
    const second = await renderDeck(template, {});
    expect(sha1).not.toHaveBeenCalled();
    expect(await entries(second)).toEqual(await entries(first));
  } finally {
    sha1.mockRestore();
  }
});

test('a copied chart keeps the compressed bytes of the template', async () => {
  const template = Buffer.from(read('SlideWithCharts'));
  const zip = await JSZip.loadAsync(template);
  const style = Object.keys(zip.files).find((n) => /charts\/style\d+/.test(n));
  for (let i = 0; i < 2; i++) {
    const output = await JSZip.loadAsync(await renderDeck(template, {}));
    const copies = Object.keys(output.files).filter((n) =>
      /charts\/style\d+/.test(n),
    );
    expect(copies.length).toBeGreaterThan(0);
    const same = copies.filter((n) =>
      Buffer.from(raw(output, n)).equals(Buffer.from(raw(zip, style))),
    );
    expect(same.length).toBeGreaterThan(0);
  }
});

test('a copy of a part whose zip header has a wrong CRC gets the right one', async () => {
  const template = Buffer.from(read('SlideWithCharts'));
  const zip = await JSZip.loadAsync(template);
  const style = Object.keys(zip.files).find((n) => /charts\/style\d+/.test(n));
  const crc = (zip.files[style] as unknown as { _data: { crc32: number } })
    ._data.crc32;
  // in the local header and in the directory
  const wrong = le32((crc ^ 1) >>> 0);
  let at = template.indexOf(le32(crc));
  expect(at).toBeGreaterThan(0);
  while (at >= 0) {
    wrong.copy(template, at);
    at = template.indexOf(le32(crc), at + 4);
  }
  for (let i = 0; i < 3; i++) {
    const output = await JSZip.loadAsync(await renderDeck(template, {}));
    // the template's own parts keep their headers, as with JSZip
    const copies = Object.keys(output.files).filter(
      (n) => /charts\/style\d+/.test(n) && !zip.files[n],
    );
    expect(copies.length).toBeGreaterThan(0);
    for (const name of copies) {
      const { crc32 } = (output.files[name] as unknown as {
        _data: { crc32: number };
      })._data;
      const bytes = await output.file(name).async('uint8array');
      expect(crc32 >>> 0).toBe(crc32Table(bytes));
    }
  }
});

const le32 = (crc: number): Buffer => {
  const bytes = Buffer.alloc(4);
  bytes.writeUInt32LE(crc >>> 0);
  return bytes;
};

test('a part name longer than a zip can hold is an error', async () => {
  const zip = new JSZip();
  zip.file(`${'a'.repeat(0x10000)}.xml`, '<a/>');
  await expect(packPptx(zip, deflateRaw, crc32Table)).rejects.toThrow(
    /part name has 65540 bytes/,
  );
});

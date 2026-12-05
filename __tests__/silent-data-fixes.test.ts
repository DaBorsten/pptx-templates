import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import Automizer, { modify, XmlElement } from '../src/index';
import ModifyTextHelper from '../src/helper/modify-text-helper';
import CellIdHelper from '../src/helper/cell-id-helper';
import { TableData } from '../src/types/table-types';
import { expectXml } from './helpers/expect-xml';

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;
const automizer = () => new Automizer({ templateDir, outputDir, verbosity: 0 });

const shape = (paragraphs: string) => {
  const doc = new DOMParser().parseFromString(
    `<p:sp xmlns:p="p" xmlns:a="a"><p:txBody>${paragraphs}</p:txBody></p:sp>`,
    'text/xml',
  );
  return {
    element: doc.documentElement as unknown as XmlElement,
    xml: () => new XMLSerializer().serializeToString(doc),
  };
};

test('setText fills an empty first paragraph instead of dropping the text', () => {
  const sp = shape(
    '<a:p><a:endParaRPr/></a:p><a:p><a:r><a:rPr b="1"/><a:t>old</a:t></a:r></a:p>',
  );
  ModifyTextHelper.setText('NEW')(sp.element);
  expect(sp.xml()).toContain(
    '<a:p><a:r><a:rPr b="1"/><a:t>NEW</a:t></a:r><a:endParaRPr/></a:p></p:txBody>',
  );

  const empty = shape('<a:p><a:endParaRPr/></a:p>');
  ModifyTextHelper.setText('NEW')(empty.element);
  expect(empty.xml()).toContain('<a:r><a:t>NEW</a:t></a:r><a:endParaRPr/>');

  const runs = shape(
    '<a:p><a:r><a:t>a</a:t></a:r><a:r><a:t>b</a:t></a:r><a:r><a:t>c</a:t></a:r></a:p>',
  );
  ModifyTextHelper.setText('NEW')(runs.element);
  expect(runs.xml()).toContain('<a:p><a:r><a:t>NEW</a:t></a:r></a:p>');
});

test('replaceText keeps $&, $$ and $\' in the data as text', async () => {
  const file = 'silent-data-replace-dollar.test.pptx';
  await automizer()
    .loadRoot('RootTemplate.pptx')
    .load('TextReplace.pptx')
    .addSlide('TextReplace.pptx', 1, (slide) => {
      slide.modifyElement(
        'replaceText',
        modify.replaceText([
          { replace: 'replace', by: { text: "$$5 and $' and $&" } },
        ]),
      );
    })
    .write(file);

  const slide = await expectXml(file, 'ppt/slides/slide2.xml');
  expect(slide.raw()).toContain("$$5 and $' and $&amp;");
});

test('modifyElement callbacks run in queued order and removeElement wins', async () => {
  const file = 'silent-data-modify-order.test.pptx';
  const order: string[] = [];
  await automizer()
    .loadRoot('RootTemplate.pptx')
    .load('SlideWithShapes.pptx', 'shapes')
    .addSlide('shapes', 1, (slide) => {
      slide.modifyElement('Titel 1', [() => order.push('A')]);
      slide.modifyElement('Titel 1', [() => order.push('B')]);
      slide.modifyElement('Cloud 1', [modify.setText('gone')]);
      slide.removeElement('Cloud 1');
    })
    .write(file);

  expect(order).toEqual(['A', 'B']);
  const slide = await expectXml(file, 'ppt/slides/slide2.xml');
  expect(slide.raw()).not.toContain('name="Cloud 1"');
  expect(slide.raw()).toContain('name="Titel 1"');
});

test('a second write() does not append the slides again', async () => {
  const pres = automizer()
    .loadRoot('RootTemplate.pptx')
    .load('SlideWithShapes.pptx', 'shapes')
    .addSlide('shapes', 1);
  await pres.write('silent-data-write-1.test.pptx');
  await pres.write('silent-data-write-2.test.pptx');
  const slides = async (file: string) =>
    (await expectXml(file, 'ppt/presentation.xml')).elements('p:sldId').length;
  expect(await slides('silent-data-write-2.test.pptx')).toBe(
    await slides('silent-data-write-1.test.pptx'),
  );
});

test('column letters continue after Z', () => {
  expect([0, 25, 26, 701, 702].map((n) => CellIdHelper.increment(n))).toEqual([
    'A',
    'Z',
    'AA',
    'ZZ',
    'AAA',
  ]);
  expect(CellIdHelper.getCellAddressString(26, 0)).toBe('AA1');
  expect(CellIdHelper.setRange('Sheet1!$B$1', 26, 3)).toBe(
    'Sheet1!$AA$1:$AA$3',
  );
});

const tableRows = async (file: string, name: string) => {
  const slide = await expectXml(file, 'ppt/slides/slide2.xml');
  const frame = Array.from(
    slide.doc().getElementsByTagName('p:graphicFrame'),
  ).find(
    (f) => f.getElementsByTagName('p:cNvPr').item(0).getAttribute('name') === name,
  );
  return Array.from(frame.getElementsByTagName('a:tr')).map((tr) =>
    Array.from(tr.getElementsByTagName('a:tc')).map((tc) => ({
      text: Array.from(tc.getElementsByTagName('a:t'))
        .map((t) => t.textContent)
        .join(''),
      merge: ['gridSpan', 'hMerge', 'rowSpan', 'vMerge']
        .filter((a) => tc.hasAttribute(a))
        .map((a) => `${a}=${tc.getAttribute(a)}`)
        .join(' '),
    })),
  );
};

const body = (rows: number, cols: number): TableData => ({
  body: Array.from({ length: rows }, (_, r) => ({
    label: `r${r}`,
    values: Array.from({ length: cols }, (_, c) => `r${r}c${c}`),
  })),
});

test('setTable with a row expand leaves the merges of other rows alone', async () => {
  const file = 'silent-data-table-row-expand.test.pptx';
  await automizer()
    .loadRoot('RootTemplate.pptx')
    .load('NestedTables.pptx', 'tables')
    .addSlide('tables', 1, (slide) => {
      slide.modifyElement(
        'NestedTable2',
        modify.setTable(body(5, 4), {
          expand: [{ mode: 'row', tag: '{{each:row}}', count: 1 }],
        }),
      );
    })
    .write(file);

  const rows = await tableRows(file, 'NestedTable2');
  expect(rows[0][1].merge).toBe('gridSpan=3');
  expect(rows[1][1].merge).toBe('gridSpan=2');
});

test('rows setTable adds do not inherit the merges of the first row', async () => {
  const file = 'silent-data-table-new-rows.test.pptx';
  await automizer()
    .loadRoot('RootTemplate.pptx')
    .load('NestedTables.pptx', 'tables')
    .addSlide('tables', 1, (slide) => {
      slide.modifyElement('NestedTable1', modify.setTable(body(5, 4)));
    })
    .write(file);

  const rows = await tableRows(file, 'NestedTable1');
  expect(rows).toHaveLength(5);
  // the template's own rows keep their merges
  expect(rows[0][1].merge).toBe('gridSpan=3');
  for (const row of rows.slice(3)) {
    expect(row.map((cell) => cell.merge)).toEqual(['', '', '', '']);
  }
  expect(rows[4].map((cell) => cell.text)).toEqual([
    'r4c0',
    'r4c1',
    'r4c2',
    'r4c3',
  ]);
});

test('a linked picture (TargetMode="External") does not break write()', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-linked-image-'));
  try {
    const zip = await JSZip.loadAsync(
      fs.readFileSync(path.join(templateDir, 'SlideWithImages.pptx')),
    );
    const relsPart = 'ppt/slides/_rels/slide1.xml.rels';
    const rels = await zip.file(relsPart)!.async('text');
    const linked = rels.replace(
      /Target="\.\.\/media\/image1\.jpg"/,
      'Target="https://example.com/a.jpg" TargetMode="External"',
    );
    expect(linked).not.toBe(rels);
    zip.file(relsPart, linked);
    const source = path.join(tmp, 'linked.pptx');
    fs.writeFileSync(source, await zip.generateAsync({ type: 'nodebuffer' }));

    const file = 'silent-data-linked-image.test.pptx';
    await automizer()
      .loadRoot('RootTemplate.pptx')
      .load(source, 'linked')
      .addSlide('linked', 1)
      .write(file);

    const out = await expectXml(file, 'ppt/slides/_rels/slide2.xml.rels');
    expect(out.raw()).toContain(
      'Target="https://example.com/a.jpg" TargetMode="External"',
    );
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('an imported image does not overwrite mediaN of the root template', async () => {
  const first = 'silent-data-media-name-1.test.pptx';
  await automizer()
    .loadRoot('RootTemplate.pptx')
    .load('EmptySlide.pptx', 'empty')
    .load('SlideWithImages.pptx', 'images')
    .addSlide('empty', 1, (slide) => slide.addElement('images', 2, 'imagePNG'))
    .write(first);

  // same picture with other bytes, so the deduplicator doesn't reuse media1
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-media-name-'));
  const zip0 = await JSZip.loadAsync(
    fs.readFileSync(path.join(templateDir, 'SlideWithImages.pptx')),
  );
  for (const png of ['ppt/media/image2.png', 'ppt/media/image3.png']) {
    const bytes = await zip0.file(png)!.async('nodebuffer');
    zip0.file(png, Buffer.concat([bytes, Buffer.from([0])]));
  }
  const source = path.join(tmp, 'changed.pptx');
  fs.writeFileSync(source, await zip0.generateAsync({ type: 'nodebuffer' }));

  const second = 'silent-data-media-name-2.test.pptx';
  try {
    await automizer()
      .loadRoot(path.join(outputDir, first))
      .load('EmptySlide.pptx', 'empty')
      .load(source, 'images')
      .addSlide('empty', 1, (slide) =>
        slide.addElement('images', 2, 'imagePNG'),
      )
      .write(second);
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }

  const zip = await JSZip.loadAsync(
    fs.readFileSync(path.join(outputDir, second)),
  );
  const media = Object.keys(zip.files).filter((f) => /media\/media/.test(f));
  expect(media.sort()).toEqual(['ppt/media/media1.png', 'ppt/media/media2.png']);
  const rels = await expectXml(second, 'ppt/slides/_rels/slide3.xml.rels');
  expect(rels.raw()).toContain('Target="../media/media2.png"');
});

import Automizer, { modify, TableData, XmlElement } from '../src/index';
import { ShapeModificationCallback } from '../src/types/types';
import { expectXml } from './helpers/expect-xml';

/**
 * Regression tests of the audit: tables as other programs write them, cell
 * fills next to borders, and large tables.
 */

const fillTable = async (
  callbacks: ShapeModificationCallback[],
  output: string,
) => {
  const pres = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    verbosity: 0,
  })
    .loadRoot('RootTemplate.pptx')
    .load('SlideWithTables.pptx', 'tables');
  pres.addSlide('tables', 1, (slide) => {
    slide.modifyElement('TableDefault', callbacks);
  });
  await pres.write(output);

  const slide = await expectXml(output, 'ppt/slides/slide2.xml');
  const frame = slide
    .elements('p:graphicFrame')
    .find(
      (element) =>
        element.getElementsByTagName('p:cNvPr')[0].getAttribute('name') ===
        'TableDefault',
    );
  return {
    frame,
    cells: Array.from(frame.getElementsByTagName('a:tr')).map((row) =>
      Array.from(row.getElementsByTagName('a:tc')),
    ),
  };
};

const body = (rows: (string | number)[][]): TableData => ({
  body: rows.map((values) => ({ values })),
});

const removeAll = (element: XmlElement, tag: string) =>
  Array.from(element.getElementsByTagName(tag)).forEach((found) =>
    found.parentNode.removeChild(found),
  );

const setParagraph = (cell: XmlElement, ...children: string[]) => {
  const [p] = Array.from(cell.getElementsByTagName('a:p'));
  while (p.firstChild) p.removeChild(p.firstChild);
  children.forEach((tag) =>
    p.appendChild(cell.ownerDocument.createElement(tag)),
  );
};

test('setTable fills cells whose paragraph has no end properties', async () => {
  const { cells } = await fillTable(
    [
      (element: XmlElement) => {
        const [a, b, c] = Array.from(element.getElementsByTagName('a:tc'));
        setParagraph(a);
        setParagraph(b, 'a:pPr');
        setParagraph(c, 'a:endParaRPr');
      },
      modify.setTable(body([['a', 'b', 'c']])),
    ],
    'audit-modify-table-empty-cells.test.pptx',
  );

  expect(cells[0].map((cell) => cell.textContent)).toEqual(['a', 'b', 'c']);
  cells[0].forEach((cell) =>
    expect(
      cell.getElementsByTagName('a:rPr')[0].getAttribute('lang') ?? '',
    ).toBe(''),
  );
  expect(
    Array.from(cells[0][0].getElementsByTagName('a:p')[0].childNodes).map(
      (node) => node.nodeName,
    ),
  ).toEqual(['a:pPr', 'a:r']);
});

test('setTable expands rows and columns without a16 ids', async () => {
  const { frame, cells } = await fillTable(
    [
      (element: XmlElement) => {
        removeAll(element, 'a:extLst');
        const [first] = Array.from(element.getElementsByTagName('a:tc'));
        setParagraph(first, 'a:r');
        const t = element.ownerDocument.createElement('a:t');
        t.appendChild(element.ownerDocument.createTextNode('{{x}}'));
        first.getElementsByTagName('a:r')[0].appendChild(t);
      },
      modify.setTable(
        body([
          [1, 2, 3],
          [4, 5, 6],
        ]),
        {
          expand: [
            { mode: 'row', tag: '{{x}}', count: 1 },
            { mode: 'column', tag: '{{x}}', count: 1 },
          ],
        },
      ),
    ],
    'audit-modify-table-expand.test.pptx',
  );

  expect(cells.map((row) => row.map((cell) => cell.textContent))).toEqual([
    ['1', '2', '3'],
    ['4', '5', '6'],
  ]);
  expect(frame.getElementsByTagName('a:gridCol')).toHaveLength(3);
});

test.each([[null], ['a:noFill'], ['a:gradFill'], ['a:solidFill']])(
  'a cell background replaces the fill of the cell (%s), not of a border',
  async (existing) => {
    const { cells } = await fillTable(
      [
        (element: XmlElement) => {
          const doc = element.ownerDocument;
          const [cell] = Array.from(element.getElementsByTagName('a:tc'));
          removeAll(cell, 'a:tcPr');
          const tcPr = doc.createElement('a:tcPr');
          cell.appendChild(tcPr);
          ['a:lnL', 'a:lnB'].forEach((tag) => {
            const line = tcPr.appendChild(doc.createElement(tag));
            const color = doc.createElement('a:srgbClr');
            color.setAttribute('val', '0000FF');
            line
              .appendChild(doc.createElement('a:solidFill'))
              .appendChild(color);
          });
          if (existing) tcPr.appendChild(doc.createElement(existing));
          tcPr.appendChild(doc.createElement('a:extLst'));
        },
        modify.setTable({
          body: [
            {
              values: ['x'],
              styles: [{ background: { type: 'srgbClr', value: 'FF0000' } }],
            },
          ],
        }),
      ],
      `audit-modify-table-fill-${existing?.slice(2) ?? 'none'}.test.pptx`,
    );

    const [tcPr] = Array.from(cells[0][0].getElementsByTagName('a:tcPr'));
    const children = Array.from(tcPr.childNodes) as XmlElement[];
    expect(children.map((node) => node.nodeName)).toEqual([
      'a:lnL',
      'a:lnB',
      'a:solidFill',
      'a:extLst',
    ]);
    expect(
      children
        .slice(0, 3)
        .map((node) =>
          node.getElementsByTagName('a:srgbClr')[0].getAttribute('val'),
        ),
    ).toEqual(['0000FF', '0000FF', 'FF0000']);
  },
);

test('large tables are filled in linear time', async () => {
  // a table has at most 1000 rows
  const count = 1000;
  const rows = Array.from({ length: count }, (_, r) =>
    [0, 1, 2, 3, 4].map((c) => r * 5 + c),
  );
  const fill = async (length: number, output: string) => {
    let duration = 0;
    const table = await fillTable(
      [
        (element: XmlElement) => {
          const start = performance.now();
          modify.setTable(body(rows.slice(0, length)))(element);
          duration = performance.now() - start;
        },
      ],
      output,
    );
    return { ...table, duration };
  };
  const quarter = await fill(
    count / 4,
    'audit-modify-table-quarter.test.pptx',
  );
  const { frame, cells, duration } = await fill(
    count,
    'audit-modify-table-large.test.pptx',
  );

  // Four times the rows: 4 if linear, 16 if quadratic. A limit in seconds
  // fails on a slow machine.
  expect(duration / quarter.duration).toBeLessThan(10);
  expect(cells).toHaveLength(count);
  expect(cells[count - 1].map((cell) => cell.textContent)).toEqual(
    rows[count - 1].map(String),
  );
  const rowIds = Array.from(frame.getElementsByTagName('a16:rowId')).map((id) =>
    id.getAttribute('val'),
  );
  expect(new Set(rowIds).size).toBe(count);
}, 90000);

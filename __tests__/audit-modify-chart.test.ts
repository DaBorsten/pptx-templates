import * as fs from 'fs';
import JSZip from 'jszip';
import { DOMParser, Element as XmlElement } from '@xmldom/xmldom';
import Automizer, {
  ChartData,
  LabelPosition,
  modify,
  read,
  WorkbookData,
} from '../src/index';
import { ShapeModificationCallback, Workbook } from '../src/types/types';

/**
 * Regression tests of the audit: chart cache, ranges and the embedded
 * workbook stay consistent, and large charts are filled in linear time.
 */

const templateDir = `${__dirname}/pptx-templates`;
const outputDir = `${__dirname}/pptx-output`;

type Part = {
  raw: string;
  all: (tag: string, in_?: XmlElement) => XmlElement[];
};

const parse = (raw: string): Part => {
  const doc = new DOMParser().parseFromString(raw, 'application/xml');
  return {
    raw,
    all: (tag, in_) => Array.from((in_ ?? doc).getElementsByTagName(tag)),
  };
};

/** Fill one chart and read the parts of its copy, the last chart written. */
const fill = async (
  template: string | Buffer,
  shape: string,
  callbacks: unknown[],
  output: string,
  slideNumber = 1,
) => {
  const pres = new Automizer({
    templateDir,
    outputDir,
    removeExistingSlides: true,
    verbosity: 0,
  })
    .loadRoot('RootTemplate.pptx')
    .load(template as string, 'charts');
  pres.addSlide('charts', slideNumber, (slide) => {
    slide.modifyElement(shape, callbacks as ShapeModificationCallback[]);
  });
  await pres.write(output);

  const buffer = fs.readFileSync(`${outputDir}/${output}`);
  const zip = await JSZip.loadAsync(buffer);
  const slides = Object.keys(zip.files)
    .map((name) => name.match(/^ppt\/slides\/slide(\d+)\.xml$/))
    .filter(Boolean)
    .map((match) => Number(match[1]));
  let slide = 0;
  let chartRelId = '';
  for (const number of slides) {
    const { all } = parse(
      await zip.file(`ppt/slides/slide${number}.xml`).async('text'),
    );
    const frame = all('p:graphicFrame').find(
      (element) => all('p:cNvPr', element)[0].getAttribute('name') === shape,
    );
    if (!frame) continue;
    slide = number;
    chartRelId = [
      ...all('c:chart', frame),
      ...all('cx:chart', frame),
    ][0].getAttribute('r:id');
  }
  const target = async (
    part: string,
    matches: (rel: XmlElement) => boolean,
  ) => {
    const rels = part.replace(/([^/]+)$/, '_rels/$1.rels');
    return parse(await zip.file(rels).async('text'))
      .all('Relationship')
      .find(matches)
      .getAttribute('Target')
      .replace(/^\.\.\//, 'ppt/');
  };
  const chartPart = await target(
    `ppt/slides/slide${slide}.xml`,
    (rel) => rel.getAttribute('Id') === chartRelId,
  );
  const workbookPart = await target(chartPart, (rel) =>
    rel.getAttribute('Target').includes('embeddings/'),
  );
  const workbook = await JSZip.loadAsync(
    await zip.file(workbookPart).async('nodebuffer'),
  );
  const table = Object.keys(workbook.files).find((name) =>
    name.startsWith('xl/tables/'),
  );
  return {
    buffer,
    slide,
    chart: parse(await zip.file(chartPart).async('text')),
    sheet: parse(await workbook.file('xl/worksheets/sheet1.xml').async('text')),
    strings: parse(await workbook.file('xl/sharedStrings.xml').async('text')),
    table: table && parse(await workbook.file(table).async('text')),
  };
};

/** The template with every part matching `pattern` in its workbooks edited. */
const editSheet = async (edit: (xml: string) => string): Promise<Buffer> => {
  const zip = await JSZip.loadAsync(
    fs.readFileSync(`${templateDir}/ChartBarsStacked.pptx`),
  );
  for (const name of Object.keys(zip.files)) {
    if (!name.endsWith('.xlsx')) continue;
    const xlsx = await JSZip.loadAsync(
      await zip.file(name).async('nodebuffer'),
    );
    const sheet = 'xl/worksheets/sheet1.xml';
    const xml = await xlsx.file(sheet).async('text');
    const edited = edit(xml);
    expect(edited).not.toBe(xml);
    xlsx.file(sheet, edited);
    zip.file(name, await xlsx.generateAsync({ type: 'nodebuffer' }));
  }
  return zip.generateAsync({ type: 'nodebuffer' });
};

const data = (values: (number | null)[], series = ['A']): ChartData => ({
  series: series.map((label) => ({ label })),
  categories: values.map((value, i) => ({
    label: `cat ${i + 1}`,
    values: series.map(() => value),
  })),
});

const points = (part: Part, wrapper: XmlElement, tag = 'c:pt') =>
  part.all(tag, wrapper).map((pt) => [pt.getAttribute('idx'), pt.textContent]);

const cell = (part: Part, address: string) =>
  part.all('c').find((c) => c.getAttribute('r') === address);

test('setChartData without categories leaves no point of the template', async () => {
  const { chart, sheet, table } = await fill(
    'ChartBarsStacked.pptx',
    'BarsStacked',
    [modify.setChartData(data([], ['A', 'B']))],
    'audit-modify-chart-empty.test.pptx',
  );

  expect(chart.all('c:ser')).toHaveLength(2);
  chart.all('c:ser').forEach((series, s) => {
    ['c:cat', 'c:val'].forEach((tag) => {
      const wrapper = chart.all(tag, series)[0];
      const column = tag === 'c:cat' ? 'A' : ['B', 'C'][s];
      expect(points(chart, wrapper)).toEqual([]);
      // like Excel: a range has at least one row, here a blank one
      expect(chart.all('c:ptCount', wrapper)[0].getAttribute('val')).toBe('1');
      expect(chart.all('c:f', wrapper)[0].textContent).toBe(
        `Tabelle1!$${column}$2:$${column}$2`,
      );
    });
  });
  expect(sheet.all('row')).toHaveLength(1);
  expect(table.all('table')[0].getAttribute('ref')).toBe('A1:C2');
});

test('scatter and extended charts can be emptied, too', async () => {
  const scatter = await fill(
    'ChartScatter.pptx',
    'Scatter',
    [modify.setChartScatter(data([]))],
    'audit-modify-chart-empty-scatter.test.pptx',
  );
  ['c:xVal', 'c:yVal'].forEach((tag) => {
    const [wrapper] = scatter.chart.all(tag);
    expect(points(scatter.chart, wrapper)).toEqual([]);
    expect(scatter.chart.all('c:ptCount', wrapper)[0].getAttribute('val')).toBe(
      '1',
    );
  });
  // the texts of labels taken from cells are data as well
  scatter.chart
    .all('c15:datalabelsRange')
    .forEach((range) => expect(points(scatter.chart, range)).toEqual([]));

  const waterfall = await fill(
    'ChartWaterfall.pptx',
    'Waterfall 1',
    [modify.setExtendedChartData(data([]))],
    'audit-modify-chart-empty-extended.test.pptx',
  );
  expect(waterfall.chart.all('cx:pt')).toHaveLength(0);
  waterfall.chart
    .all('cx:lvl')
    .forEach((lvl) => expect(lvl.getAttribute('ptCount')).toBe('1'));
  expect(waterfall.sheet.all('row')).toHaveLength(1);
});

test('labels taken from cells are cut to the number of categories', async () => {
  const { chart } = await fill(
    'ChartScatter.pptx',
    'Scatter',
    [
      modify.setChartScatter({
        series: [{ label: 'A' }],
        categories: [{ label: 'one', values: [{ x: 1, y: 2 }] }],
      }),
    ],
    'audit-modify-chart-label-range.test.pptx',
  );

  const [range] = chart.all('c15:datalabelsRange');
  expect(points(chart, range)).toEqual([['0', 'one']]);
});

test('setDataLabelAttributes changes only the attributes given', async () => {
  const flags = [
    'c:showLegendKey',
    'c:showVal',
    'c:showCatName',
    'c:showSerName',
    'c:showPercent',
    'c:showBubbleSize',
    'c:showLeaderLines',
  ];
  const run = async (callbacks: unknown[], output: string) => {
    const { chart } = await fill(
      'ChartBarsStackedLabels.pptx',
      'BarsStacked',
      callbacks,
      output,
    );
    const labels = chart.all('c:dLbls')[0];
    return flags.map((tag) => chart.all(tag, labels)[0]?.getAttribute('val'));
  };
  const file = 'audit-modify-chart-labels.test.pptx';
  const template = await run([], file);
  expect(template[1]).toBe('1');

  expect(
    await run(
      [modify.setDataLabelAttributes({ dLblPos: LabelPosition.Center })],
      file,
    ),
  ).toEqual(template);

  const styled = data([1, 2]);
  styled.series[0].style = {
    label: { color: { type: 'srgbClr', value: 'FF0000' } },
  };
  expect(await run([modify.setChartData(styled)], file)).toEqual(template);

  // an explicit false still hides them
  const hidden = await run(
    [modify.setDataLabelAttributes({ showVal: false })],
    file,
  );
  expect(hidden[1]).toBe('0');
});

test('a null value of an earlier run can be filled again', async () => {
  const first = await fill(
    'ChartBarsStacked.pptx',
    'BarsStacked',
    [modify.setChartData(data([1, null]))],
    'audit-modify-chart-null-source.test.pptx',
  );

  const workbookData: WorkbookData = [];
  const { chart, sheet } = await fill(
    first.buffer,
    'BarsStacked',
    [
      read.readWorkbookData(workbookData),
      modify.setChartData(data([5, 6, 7, 8])),
    ],
    'audit-modify-chart-null-refill.test.pptx',
    first.slide,
  );

  expect(workbookData.slice(1)).toEqual([
    ['cat 1', 1],
    ['cat 2', null],
  ]);
  expect(points(chart, chart.all('c:val')[0])).toEqual([
    ['0', '5'],
    ['1', '6'],
    ['2', '7'],
    ['3', '8'],
  ]);
  expect(cell(sheet, 'B5').textContent).toBe('8');
});

test('left out cells of a sheet cannot fill the memory', () => {
  const readRows = (count: number) => {
    const rows = Array.from(
      { length: count },
      (_, i) => `<row><c r="XFD${i + 1}"><v>1</v></c></row>`,
    );
    const sheet = new DOMParser().parseFromString(
      `<sheetData>${rows.join('')}</sheetData>`,
      'application/xml',
    );
    const workbookData: WorkbookData = [];
    read.readWorkbookData(workbookData)(null, null, {
      sheet,
    } as unknown as Workbook);
    return workbookData;
  };

  const [row] = readRows(1);
  expect(row).toHaveLength(16384);
  expect(row[16383]).toBe(1);
  // 16,383 empty cells per row
  expect(() => readRows(62)).toThrow(/leaves out more than 1000000 cells/);
});

test('a data label suffix is sanitized and in schema order', async () => {
  const chartData = data([1]);
  chartData.categories[0].styles = [
    { label: { suffix: { text: 'x\u0001 %' } } },
  ];
  const { chart } = await fill(
    'ChartBarsStackedLabels.pptx',
    'BarsStacked',
    [
      (_: XmlElement, chartXml: XmlElement) => {
        // as PowerPoint writes it for labels with a number format
        for (const labels of Array.from(
          chartXml.getElementsByTagName('c:dLbls'),
        )) {
          const numFmt = labels.ownerDocument.createElement('c:numFmt');
          numFmt.setAttribute('formatCode', '0.0');
          numFmt.setAttribute('sourceLinked', '0');
          labels.insertBefore(numFmt, labels.firstChild);
        }
      },
      modify.setChartData(chartData),
    ],
    'audit-modify-chart-suffix.test.pptx',
  );

  const [label] = chart.all('c:dLbl');
  expect(Array.from(label.childNodes).map((node) => node.nodeName)).toEqual([
    'c:idx',
    'c:tx',
    'c:numFmt',
  ]);
  expect(chart.all('a:t', label).map((t) => t.textContent)).toEqual([
    '[VALUE]',
    'x %',
  ]);
});

test('worksheet cells without value or with a formula take the data', async () => {
  const template = await editSheet((xml) =>
    xml
      .replace('<c r="B2"><v>20</v></c>', '<c r="B2" s="1"/>')
      .replace('<c r="B3"><v>10</v></c>', '<c r="B3"><f>1+9</f><v>10</v></c>')
      .replace(
        /<c r="A2" t="s"><v>\d+<\/v><\/c>/,
        '<c r="A2" t="inlineStr"><is><t>old</t></is></c>',
      )
      .replace(/(<c r="A1" t="s">)(<v>)/, '$1<f>TRIM(" ")</f>$2'),
  );
  const { sheet, strings } = await fill(
    template,
    'BarsStacked',
    [modify.setChartData(data([5, 6]))],
    'audit-modify-chart-cells.test.pptx',
  );

  expect(cell(sheet, 'B2').textContent).toBe('5');
  expect(cell(sheet, 'B3').textContent).toBe('6');
  expect(sheet.all('f', cell(sheet, 'B3'))).toHaveLength(0);
  expect(sheet.all('is')).toHaveLength(0);
  const label = Number(cell(sheet, 'A2').textContent);
  expect(strings.all('si')[label].textContent).toBe('cat 1');
  // the data does not write this cell
  expect(sheet.all('f', cell(sheet, 'A1'))).toHaveLength(1);
});

test('a sheet name with an exclamation mark keeps its ranges', async () => {
  const { chart } = await fill(
    'ChartBarsStacked.pptx',
    'BarsStacked',
    [
      (_: XmlElement, chartXml: XmlElement) => {
        for (const f of Array.from(chartXml.getElementsByTagName('c:f'))) {
          f.textContent = f.textContent.replace('Tabelle1', "'Q1!A'");
        }
      },
      modify.setChartData(data([5, 6])),
    ],
    'audit-modify-chart-sheet-name.test.pptx',
  );

  expect(chart.all('c:f').map((f) => f.textContent)).toEqual([
    "'Q1!A'!$B$1",
    "'Q1!A'!$A$2:$A$3",
    "'Q1!A'!$B$2:$B$3",
  ]);
});

test('equal series labels get unique worksheet headers', async () => {
  const { chart, sheet, strings, table } = await fill(
    'ChartBarsStacked.pptx',
    'BarsStacked',
    [modify.setChartData(data([1], ['Total', 'total', 'Total2', '']))],
    'audit-modify-chart-headers.test.pptx',
  );

  const names = table
    .all('tableColumn')
    .map((column) => column.getAttribute('name'));
  expect(names).toEqual([' ', 'Total', 'total2', 'Total22', ' 2']);
  // a header cell has to match the name of its column
  const header = ['B1', 'C1', 'D1', 'E1'].map(
    (address) =>
      strings.all('si')[Number(cell(sheet, address).textContent)].textContent,
  );
  expect(header).toEqual(names.slice(1));
  // the slide shows the labels as given
  expect(
    chart.all('c:tx').map((tx) => chart.all('c:v', tx)[0]?.textContent),
  ).toEqual(expect.arrayContaining(['Total', 'total', 'Total2', '']));
});

test('charts with many categories are filled in linear time', async () => {
  const count = 3000;
  const values = Array.from({ length: count }, (_, i) => i);
  let duration = 0;
  const timed = (callback: (...args: unknown[]) => void) => [
    (...args: unknown[]) => {
      const start = Date.now();
      callback(...args);
      duration = Date.now() - start;
    },
  ];

  const bars = await fill(
    'ChartBarsStacked.pptx',
    'BarsStacked',
    timed(
      modify.setChartData(data(values, ['A', 'B', 'C'])) as (
        ...args: unknown[]
      ) => void,
    ),
    'audit-modify-chart-large.test.pptx',
  );
  // took minutes
  expect(duration).toBeLessThan(20000);
  expect(bars.chart.all('c:pt')).toHaveLength(3 + 3 * 2 * count);
  expect(cell(bars.sheet, `D${count + 1}`).textContent).toBe('2999');

  const waterfall = await fill(
    'ChartWaterfall.pptx',
    'Waterfall 1',
    timed(
      modify.setExtendedChartData(data(values)) as (...args: unknown[]) => void,
    ),
    'audit-modify-chart-large-extended.test.pptx',
  );
  expect(duration).toBeLessThan(10000);
  expect(waterfall.chart.all('cx:pt')).toHaveLength(2 * count);
}, 90000);

const childNames = (element: XmlElement) =>
  Array.from(element.childNodes).map((node) => node.nodeName);

const direct = (element: XmlElement, tag: string) =>
  Array.from(element.childNodes).find(
    (node) => node.nodeName === tag,
  ) as XmlElement;

/** Edit the chart as the template would have it, before the modifiers run. */
const editChart =
  (edit: (chart: XmlElement) => void) => (_: XmlElement, chart: XmlElement) =>
    edit(chart);

test.each(['a:gradFill', 'a:noFill', null])(
  'a series color replaces the fill of the series (%s), not of its outline',
  async (existing) => {
    const styled = data([1]);
    styled.series[0].style = { color: { type: 'srgbClr', value: 'FF0000' } };
    const { chart } = await fill(
      'ChartBarsStacked.pptx',
      'BarsStacked',
      [
        editChart((xml) => {
          const spPr = direct(xml.getElementsByTagName('c:ser')[0], 'c:spPr');
          while (spPr.firstChild) spPr.removeChild(spPr.firstChild);
          const doc = spPr.ownerDocument;
          if (existing) spPr.appendChild(doc.createElement(existing));
          const color = doc.createElement('a:srgbClr');
          color.setAttribute('val', '00FF00');
          spPr
            .appendChild(doc.createElement('a:ln'))
            .appendChild(doc.createElement('a:solidFill'))
            .appendChild(color);
        }),
        modify.setChartData(styled),
      ],
      'audit-modify-chart-series-fill.test.pptx',
    );

    const spPr = direct(chart.all('c:ser')[0], 'c:spPr');
    expect(childNames(spPr)).toEqual(['a:solidFill', 'a:ln']);
    expect(
      chart.all('a:srgbClr', spPr).map((color) => color.getAttribute('val')),
    ).toEqual(['FF0000', '00FF00']);
  },
);

test('each series of an extended chart has its own values', async () => {
  const series = async (count: number) => {
    const { chart } = await fill(
      'ChartWaterfall.pptx',
      'Waterfall 1',
      [
        // a template with more series than the data
        modify.setExtendedChartData(data([0, 0], ['x', 'y', 'z'])),
        modify.setExtendedChartData({
          series: ['A', 'B'].slice(0, count).map((label) => ({ label })),
          categories: [
            { label: 'one', values: [1, 10].slice(0, count) },
            { label: 'two', values: [2, 20].slice(0, count) },
          ],
        }),
      ],
      `audit-modify-chart-extended-${count}.test.pptx`,
    );
    const values = chart
      .all('cx:data')
      .map((entry) => [
        entry.getAttribute('id'),
        chart
          .all('cx:pt', chart.all('cx:numDim', entry)[0])
          .map((pt) => pt.textContent),
      ]);
    return {
      values,
      refs: chart.all('cx:dataId').map((dataId) => dataId.getAttribute('val')),
    };
  };

  expect(await series(1)).toEqual({ values: [['0', ['1', '2']]], refs: ['0'] });
  expect(await series(2)).toEqual({
    values: [
      ['0', ['1', '2']],
      ['1', ['10', '20']],
    ],
    refs: ['0', '1'],
  });
});

test('an empty point of an extended chart can be filled', async () => {
  const { chart } = await fill(
    'ChartWaterfall.pptx',
    'Waterfall 1',
    [
      editChart((xml) =>
        Array.from(xml.getElementsByTagName('cx:pt')).forEach((pt) => {
          while (pt.firstChild) pt.removeChild(pt.firstChild);
        }),
      ),
      modify.setExtendedChartData(data([5, null])),
    ],
    'audit-modify-chart-extended-empty-point.test.pptx',
  );

  expect(points(chart, chart.all('cx:numDim')[0], 'cx:pt')).toEqual([
    ['0', '5'],
    ['1', ''],
  ]);
});

test.each([
  [undefined, '4'],
  [2, '2'],
  [0, '0'],
])('setWaterFallColumnTotalToLast(%s)', async (index, expected) => {
  const { chart } = await fill(
    'ChartWaterfall.pptx',
    'Waterfall 1',
    [
      modify.setExtendedChartData(data([1, 2, 3, 4, 5])),
      modify.setWaterFallColumnTotalToLast(index),
    ],
    'audit-modify-chart-total.test.pptx',
  );

  expect(chart.all('cx:idx').map((idx) => idx.getAttribute('val'))).toEqual([
    expected,
  ]);
});

test('setDataLabelAttributes changes the series, not a label of one point', async () => {
  const flags = ['c:showVal', 'c:showSerName'];
  const labels = async (callbacks: unknown[]) => {
    const { chart } = await fill(
      'ChartBarsStackedLabels.pptx',
      'BarsStackedFmtLabels',
      callbacks,
      'audit-modify-chart-point-label.test.pptx',
      2,
    );
    const dLbls = chart
      .all('c:dLbls')
      .find((element) => direct(element, 'c:dLbl'));
    return [dLbls, direct(dLbls, 'c:dLbl')].map((element) =>
      flags.map((tag) => direct(element, tag)?.getAttribute('val')),
    );
  };
  const [, point] = await labels([]);

  expect(
    await labels([
      modify.setDataLabelAttributes({ showVal: false, showSerName: true }),
    ]),
  ).toEqual([['0', '1'], point]);
});

test('setChartTitle replaces the whole title of the chart only', async () => {
  const titles = async (edit: (title: XmlElement) => void) => {
    const { chart } = await fill(
      'ChartBarsStacked.pptx',
      'BarsStacked',
      [
        editChart((xml) => {
          const element = xml.getElementsByTagName('c:chart')[0];
          const doc = element.ownerDocument;
          const add = (parent: XmlElement, tag: string) =>
            parent.appendChild(doc.createElement(tag)) as XmlElement;
          const old = direct(element, 'c:title');
          if (old) element.removeChild(old);
          const title = doc.createElement('c:title');
          const rich = add(add(title, 'c:tx'), 'c:rich');
          add(rich, 'a:bodyPr');
          const p = add(rich, 'a:p');
          ['Old', ' title'].forEach((text) => {
            add(add(p, 'a:r'), 'a:t').textContent = text;
          });
          edit(title);
        }),
        modify.setChartTitle('New & short'),
      ],
      'audit-modify-chart-title.test.pptx',
    );
    return chart
      .all('c:title')
      .map((title) => [title.parentNode.nodeName, title.textContent]);
  };

  expect(
    await titles((title) => {
      const chart = title.ownerDocument.getElementsByTagName('c:chart')[0];
      chart.insertBefore(title, chart.firstChild);
    }),
  ).toEqual([['c:chart', 'New & short']]);
  expect(
    await titles((title) => {
      const axis = title.ownerDocument.getElementsByTagName('c:valAx')[0];
      axis.insertBefore(title, direct(axis, 'c:numFmt'));
    }),
  ).toEqual([['c:valAx', 'Old title']]);
});

test('readWorkbookData keeps columns and texts', async () => {
  const template = await editSheet((xml) =>
    xml
      .replace(/<c r="B2".*?<\/c>/, '')
      .replace(
        /<c r="A3".*?<\/c>/,
        '<c r="A3" t="str"><f>"007"</f><v>007</v></c>',
      )
      .replace(
        /<c r="A4".*?<\/c>/,
        '<c r="A4" t="inlineStr"><is><r><t>We</t></r><r><t>st</t></r>' +
          '<rPh sb="0" eb="1"><t>x</t></rPh></is></c>',
      )
      .replace(/<c r="B4".*?<\/c>/, '<c r="B4" t="e"><v>#N/A</v></c>')
      .replace(/<c r="A5".*?<\/c><c r="B5".*?<\/c>/, ''),
  );
  const workbookData: WorkbookData = [];
  let lookups = 0;
  await fill(
    template,
    'BarsStacked',
    [
      (_: XmlElement, __: XmlElement, workbook: Workbook) => {
        const strings = workbook.sharedStrings;
        const find = strings.getElementsByTagName.bind(strings);
        strings.getElementsByTagName = (tag: string) => {
          lookups++;
          return find(tag);
        };
        read.readWorkbookData(workbookData)(undefined, undefined, workbook);
        strings.getElementsByTagName = find;
      },
    ],
    'audit-modify-chart-read.test.pptx',
  );

  expect(workbookData.slice(1).map((row) => row.slice(0, 2))).toEqual([
    ['Kategorie 1', null],
    ['007', 10],
    ['West', '#N/A'],
    [null, null],
  ]);
  expect(workbookData[1][2]).toBe(20);
  expect(typeof workbookData[4][2]).toBe('number');
  // each search walks all strings
  expect(lookups).toBe(1);
});

test.each(['$A$4', 'A4', 'A$4'])(
  'ranges follow the data if the template has it at %s',
  async (address) => {
    const { chart, sheet } = await fill(
      'ChartBarsStacked.pptx',
      'BarsStacked',
      [
        editChart((xml) =>
          Array.from(xml.getElementsByTagName('c:f')).forEach((f) => {
            f.textContent = `Tabelle1!${address}`;
          }),
        ),
        modify.setChartData(data([5, 6])),
      ],
      'audit-modify-chart-range-row.test.pptx',
    );

    expect(chart.all('c:f').map((f) => f.textContent)).toEqual([
      'Tabelle1!$B$1',
      'Tabelle1!$A$2:$A$3',
      'Tabelle1!$B$2:$B$3',
    ]);
    expect(cell(sheet, 'B3').textContent).toBe('6');
  },
);

test('a series without a name gets the label and keeps its categories', async () => {
  const { chart } = await fill(
    'ChartBarsStacked.pptx',
    'BarsStacked',
    [
      editChart((xml) => {
        const [first, second] = Array.from(xml.getElementsByTagName('c:ser'));
        first.removeChild(direct(first, 'c:tx'));
        // a name that is not linked to the sheet
        const tx = direct(second, 'c:tx');
        while (tx.firstChild) tx.removeChild(tx.firstChild);
        tx.appendChild(tx.ownerDocument.createElement('c:v'));
      }),
      modify.setChartData(data([1, 2], ['A', 'B'])),
    ],
    'audit-modify-chart-unnamed.test.pptx',
  );

  chart.all('c:ser').forEach((series, s) => {
    expect(childNames(series).slice(0, 3)).toEqual([
      'c:idx',
      'c:order',
      'c:tx',
    ]);
    expect(direct(series, 'c:tx').textContent).toBe(['A', 'B'][s]);
    const categories = direct(series, 'c:cat');
    expect(chart.all('c:f', categories)[0].textContent).toBe(
      'Tabelle1!$A$2:$A$3',
    );
    expect(points(chart, categories)).toEqual([
      ['0', 'cat 1'],
      ['1', 'cat 2'],
    ]);
  });
});

test.each([
  ['ChartScatter.pptx', 'Scatter', modify.setChartScatter, []],
  ['ChartBubbles.pptx', 'Bubbles', modify.setChartBubbles, ['c:bubbleSize']],
])('%s takes a null point', async (template, shape, modifier, extra) => {
  const { chart } = await fill(
    template,
    shape,
    [
      modifier({
        series: [{ label: 'A' }],
        categories: [
          { label: '1', values: [{ x: 1, y: 1, size: 1 }] },
          { label: '2', values: [null] },
          { label: '3', values: [{ x: 3, y: 3, size: 3 }] },
        ],
      }),
    ],
    `audit-modify-chart-null-${shape}.test.pptx`,
  );

  ['c:xVal', 'c:yVal', ...extra].forEach((tag) =>
    expect(points(chart, chart.all(tag)[0])).toEqual([
      ['0', '1'],
      ['1', ''],
      ['2', '3'],
    ]),
  );
});

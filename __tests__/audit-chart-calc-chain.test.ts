import * as fs from 'fs';
import JSZip from 'jszip';
import Automizer, { modify } from '../src/index';

const dir = __dirname;
const WORKBOOK = /^ppt\/embeddings\/.*\.xlsx$/;

// Excel repairs a workbook whose calcChain.xml lists a cell without formula
test('a chart workbook loses its list of formula cells with the formulas', async () => {
  const deck = await JSZip.loadAsync(
    fs.readFileSync(`${dir}/pptx-templates/ChartBarsStacked.pptx`),
  );
  for (const [workbook] of deck.file(WORKBOOK).map((f) => [f.name])) {
    const xlsx = await JSZip.loadAsync(
      await deck.file(workbook).async('nodebuffer'),
    );
    const edit = async (file: string, from: string, to: string) => {
      const xml = await xlsx.file(file).async('string');
      expect(xml).toContain(from);
      xlsx.file(file, xml.replace(from, to));
    };
    const sheet = 'xl/worksheets/sheet1.xml';
    await edit(sheet, '<c r="B3"><v>', '<c r="B3"><f>1+9</f><v>');
    await edit(
      '[Content_Types].xml',
      '</Types>',
      '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
    );
    await edit(
      'xl/_rels/workbook.xml.rels',
      '</Relationships>',
      '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
    );
    xlsx.file(
      'xl/calcChain.xml',
      '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B3" i="1"/></calcChain>',
    );
    deck.file(workbook, await xlsx.generateAsync({ type: 'nodebuffer' }));
  }

  const file = 'audit-chart-calc-chain.test.pptx';
  await new Automizer({
    templateDir: `${dir}/pptx-templates`,
    outputDir: `${dir}/pptx-output`,
    removeExistingSlides: true,
  })
    .loadRoot('RootTemplate.pptx')
    .load(await deck.generateAsync({ type: 'nodebuffer' }), 'charts')
    .addSlide('charts', 1, (slide) =>
      slide.modifyElement('BarsStacked', [
        modify.setChartData({
          series: [{ label: 'A' }],
          categories: [
            { label: 'a', values: [5] },
            { label: 'b', values: [6] },
          ],
        }),
      ]),
    )
    .write(file);

  const output = await JSZip.loadAsync(
    fs.readFileSync(`${dir}/pptx-output/${file}`),
  );
  const created = output
    .file(WORKBOOK)
    .filter((f) => f.name.includes('-created-'));
  let written = 0;
  for (const workbook of created) {
    const xlsx = await JSZip.loadAsync(await workbook.async('nodebuffer'));
    const sheet = await xlsx.file('xl/worksheets/sheet1.xml').async('string');
    if (!sheet.includes('<c r="B3"><v>6</v></c>')) continue;
    written++;
    expect(xlsx.file('xl/calcChain.xml')).toBeNull();
    for (const part of ['[Content_Types].xml', 'xl/_rels/workbook.xml.rels']) {
      expect(await xlsx.file(part).async('string')).not.toContain('calcChain');
    }
  }
  expect(written).toBe(1);
});

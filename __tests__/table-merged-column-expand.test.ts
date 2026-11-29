import Automizer from '../src';
import { ModifyTable } from '../src/modify/modify-table';
import { expectXml } from './helpers/expect-xml';

// Row 0 becomes one cell spanning all 4 columns, then a column is added after
// one of the covered (hMerge) cells.
test.each([1, 2, 3])(
  'a column added after merged column %i widens the span',
  async (column) => {
    const pres = new Automizer({
      templateDir: `${__dirname}/pptx-templates`,
      outputDir: `${__dirname}/pptx-output`,
      removeExistingSlides: true,
      verbosity: 0,
    })
      .loadRoot('RootTemplate.pptx')
      .load('SlideWithTables.pptx', 'tables');

    pres.addSlide('tables', 1, (slide) => {
      slide.modifyElement('TableDefault', (element) => {
        const row = element.getElementsByTagName('a:tr').item(0);
        const cells = Array.from(row.getElementsByTagName('a:tc'));
        cells[0].setAttribute('gridSpan', '4');
        cells.slice(1).forEach((cell) => cell.setAttribute('hMerge', '1'));
        new ModifyTable(element).expandColumns(1, column);
      });
    });

    const output = `table-merged-column-expand-${column}.test.pptx`;
    await pres.write(output);

    const slide = await expectXml(output, 'ppt/slides/slide2.xml');
    const row = slide.doc().getElementsByTagName('a:tr').item(0);
    const spans = Array.from(row.getElementsByTagName('a:tc'), (cell) =>
      cell.getAttribute('gridSpan'),
    );
    expect(spans[0]).toBe('5');
    expect(spans).toHaveLength(5);
  },
);

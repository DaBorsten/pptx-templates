import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import JSZip from 'jszip';
import Automizer from '../src/automizer';
import { expectXml } from './helpers/expect-xml';

test('create presentation and append diagrams', async () => {
  const automizer = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
  });

  const pres = automizer
    .loadRoot(`RootTemplate.pptx`)
    .load(`EmptySlide.pptx`, 'empty')
    .load(`SlideWithDiagrams.pptx`, 'diagrams');

  pres.addSlide('diagrams', 1);
  pres.addSlide('diagrams', 2);

  pres.addSlide('empty', 1, (slide) => {
    slide.addElement('diagrams', 1, 'MatrixDiagram')
  });
  pres.addSlide('empty', 1, (slide) => {
    slide.addElement('diagrams', 3, 'SmartArt (Diagram)')
  });

  const result = await pres.write(`add-slide-diagrams.test.pptx`);

  expect(result.slides).toBe(5);
});

test('a picture SmartArt keeps its pictures, parts need not share a number', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-smartart-'));
  try {
    const zip = await JSZip.loadAsync(
      fs.readFileSync(`${__dirname}/pptx-templates/SmartArt.pptx`),
    );
    const move = async (from: string, to: string) => {
      zip.file(to, await zip.file(from)!.async('nodebuffer'));
      zip.remove(from);
    };
    await move('ppt/diagrams/layout1.xml', 'ppt/diagrams/layout7.xml');
    const slideRels = 'ppt/slides/_rels/slide1.xml.rels';
    zip.file(
      slideRels,
      (await zip.file(slideRels)!.async('text')).replace(
        'layout1.xml"',
        'layout7.xml"',
      ),
    );
    const types = '[Content_Types].xml';
    zip.file(
      types,
      (await zip.file(types)!.async('text')).replace(
        '/ppt/diagrams/layout1.xml',
        '/ppt/diagrams/layout7.xml',
      ),
    );
    const picRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/pic1.png"/>' +
      '</Relationships>';
    zip.file('ppt/diagrams/_rels/data1.xml.rels', picRels);
    zip.file('ppt/diagrams/_rels/drawing1.xml.rels', picRels);
    zip.file('ppt/media/pic1.png', fs.readFileSync(`${__dirname}/media/test.png`));
    const source = path.join(tmp, 'PictureSmartArt.pptx');
    fs.writeFileSync(source, await zip.generateAsync({ type: 'nodebuffer' }));

    const file = 'add-slide-diagrams-pictures.test.pptx';
    await new Automizer({
      templateDir: `${__dirname}/pptx-templates`,
      outputDir: `${__dirname}/pptx-output`,
      verbosity: 0,
    })
      .loadRoot('RootTemplate.pptx')
      .load('EmptySlide.pptx', 'empty')
      .load(source, 'smart')
      .addSlide('empty', 1, (slide) => {
        slide.addElement('smart', 1, '@SmartArt Hexagons');
      })
      .write(file);

    const out = await JSZip.loadAsync(
      fs.readFileSync(`${__dirname}/pptx-output/${file}`),
    );
    const rels = await expectXml(file, 'ppt/slides/_rels/slide2.xml.rels');
    const relTo = (target: string) =>
      Array.from(rels.doc().getElementsByTagName('Relationship')).find(
        (r) => r.getAttribute('Target') === target,
      );
    // the layout part came from layout7.xml
    expect(relTo('../diagrams/layout1.xml')).toBeDefined();
    expect(await out.file('ppt/diagrams/layout1.xml')!.async('text')).toBe(
      await zip.file('ppt/diagrams/layout7.xml')!.async('text'),
    );
    for (const part of ['data1', 'drawing1']) {
      const partRels = await expectXml(file, `ppt/diagrams/_rels/${part}.xml.rels`);
      expect(partRels.raw()).toContain('Target="../media/pic1.png-diagram-1.png"');
    }
    expect(out.file('ppt/media/pic1.png-diagram-1.png')).not.toBeNull();
    // the data part names the new drawing relationship
    const drawingRel = relTo('../diagrams/drawing1.xml')!;
    const data = await expectXml(file, 'ppt/diagrams/data1.xml');
    expect(data.raw()).toContain(
      `relId="${drawingRel.getAttribute('Id')}"`,
    );
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

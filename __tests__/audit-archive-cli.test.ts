import fs from 'fs';
import os from 'os';
import path from 'path';
import JSZip from 'jszip';
import { runCli } from '../src/extensions/cli';

test('render reads a data file with a byte order mark', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'cli-'));
  const at = (name: string) => path.join(dir, name);
  try {
    const zip = await JSZip.loadAsync(
      fs.readFileSync(`${__dirname}/pptx-templates/SlideWithNotes.pptx`),
    );
    const slide = 'ppt/slides/slide1.xml';
    const xml = await zip.file(slide).async('string');
    zip.file(slide, xml.replace(/<a:t>[^<]*<\/a:t>/, '<a:t>{{name}}</a:t>'));
    fs.writeFileSync(
      at('deck.pptx'),
      await zip.generateAsync({ type: 'nodebuffer' }),
    );
    fs.writeFileSync(at('data.json'), '\ufeff{"name":"Ada"}');
    fs.writeFileSync(at('broken.json'), '{"name":');
    const errors: string[] = [];
    const render = (data: string) =>
      runCli(
        ['render', at('deck.pptx'), '--data', at(data), '-o', at('out.pptx')],
        { stdout: () => undefined, stderr: (text) => void errors.push(text) },
      );
    expect([await render('data.json'), errors]).toEqual([0, []]);
    const output = await JSZip.loadAsync(fs.readFileSync(at('out.pptx')));
    expect(
      await output.file(/slides\/slide\d+\.xml$/)[0].async('string'),
    ).toContain('<a:t>Ada</a:t>');
    expect(await render('broken.json')).toBe(2);
    expect(errors.join('')).toMatch(/Cannot read data .*broken\.json/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

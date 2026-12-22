// Run after bun run build. To compare two builds, first run this script
// with --baseline on the old build, then without it on the new build.
// Open __tests__/browser-output/bench.html locally in the same browser,
// or run node tools/fork/run-bench-chrome.mjs for headless Chrome.
// For the flow case run bun run test __tests__/browser-bundle.test.ts first.
import { build } from 'esbuild';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import JSZip from 'jszip';

const dir = '__tests__/browser-output';
const baseline = process.argv.includes('--baseline');
const name = baseline ? 'baseline' : 'candidate';
await build({
  entryPoints: ['__tests__/browser/entry.ts'],
  bundle: true,
  platform: 'browser',
  globalName: name,
  outfile: dir + '/' + name + '.js',
});
if (baseline) process.exit(0);

const read = (file) => readFileSync('__tests__/' + file, 'base64');
const decks = {};
for (const deck of [
  'TemplateLogic',
  'SlideWithImages',
  'SlideWithCharts',
  'SlideWithTables',
]) {
  decks[deck] = read('pptx-templates/' + deck + '.pptx');
}
// A deck like a company template: 31 slides, 7 masters, charts, pictures,
// tables; XML deflated with CRLF after the declaration, pictures and
// workbooks stored, as PowerPoint does
const require = createRequire(import.meta.url);
const { default: Automizer } = require('../../dist');
const pres = new Automizer({
  templateDir: '__tests__/pptx-templates',
  removeExistingSlides: true,
  autoImportSlideMasters: true,
  verbosity: 0,
})
  .loadRoot('TemplateLogic.pptx')
  .load('TemplateLogic.pptx', 'tl')
  .load('SlideWithImages.pptx', 'img')
  .load('SlideWithCharts.pptx', 'ch')
  .load('SlideWithTables.pptx', 'tab')
  .load('SlideMasters.pptx', 'ms');
pres.addSlide('ms', 1);
for (let i = 0; i < 6; i++) [1, 2, 3].forEach((n) => pres.addSlide('tl', n));
[1, 2].forEach((n) => pres.addSlide('img', n));
[1, 2].forEach((n) => pres.addSlide('ch', n));
[1, 2, 3].forEach((n) => pres.addSlide('tab', n));
[2, 3].forEach((n) => pres.addSlide('ms', n));
[1, 2, 3].forEach((n) => pres.addSlide('tl', n));
const generated = await JSZip.loadAsync(await (await pres.getJSZip()).generateAsync({ type: 'nodebuffer' }));
const company = new JSZip();
for (const file of Object.values(generated.files)) {
  if (file.dir) continue;
  const xml = /\.(xml|rels)$/.test(file.name);
  const content = xml
    ? (await file.async('string')).replace(/^(<\?xml[^>]*\?>)\r?\n?/, '$1\r\n')
    : await file.async('uint8array');
  company.file(file.name, content, { compression: xml ? 'DEFLATE' : 'STORE' });
}
decks['31 slides, 7 masters'] = (
  await company.generateAsync({ type: 'nodebuffer' })
).toString('base64');
const flow = 'pptx-output/browser-bundle-template.pptx';
if (existsSync('__tests__/' + flow)) decks.flow = read(flow);
const fonts = ['LiberationSans-Regular.ttf', 'LiberationSans-Bold.ttf'].map(
  (name) => ({
    name,
    data: read('fonts/' + name),
  }),
);

// Only this function runs in the browser. Decode fixtures before timing.
async function measure(decks, fonts, logo) {
  const bytes = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
  const options = {
    fonts: fonts.map((f) => ({ name: f.name, data: bytes(f.data) })),
    systemFonts: false,
    additionalJsContext: { euro: (n) => n.toFixed(2) + ' €' },
  };
  const data = {
    kunde: {
      vip: true,
      adresse: { strasse: 'Hauptstr. 1', plz: '53111', ort: 'Bonn' },
      ansprechpartner: { vorname: 'Grace', nachname: 'Hopper' },
    },
    angebot: { gueltigBis: '31.12.2026' },
    produkte: [
      { name: 'Äpfel', menge: 3, preis: 1.5 },
      { name: 'Birnen', menge: 2, preis: 2 },
    ],
    summe: 8.5,
    rabatt: 0,
    themen: ['Obst', 'Gemüse'],
    anhaenge: [{ titel: 'AGB' }],
  };
  const list = {
    vip: true,
    logo: bytes(logo),
    items: Array.from({ length: 40 }, (_, i) => ({
      title: i + 1 + '. Entry',
      text: 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. '
        .repeat(2)
        .slice(0, 40 + ((i * 37) % 160))
        .trim(),
    })),
  };
  const builds = globalThis.baseline
    ? [globalThis.baseline, globalThis.candidate]
    : [globalThis.candidate];
  const log = (line) =>
    (globalThis.document.querySelector('pre').textContent += line + '\n');
  log(navigator.userAgent);
  log('Median renderDeck (ms), 41 samples after 5 warm-ups');
  log('new: bytes never seen; fresh: a copy of the bytes; reused: same buffer');
  log(builds.length === 2 ? 'Baseline → candidate (time saved)' : 'Candidate');
  decks['30 slides'] = decks.TemplateLogic;
  for (const [name, encoded] of Object.entries(decks)) {
    const source = bytes(encoded);
    const opts =
      name === '30 slides'
        ? { ...options, slides: Array(10).fill([1, 2, 3]).flat() }
        : options;
    for (const mode of ['new', 'fresh', 'reused']) {
      const times = builds.map(() => []);
      for (let i = -5; i < 41; i++) {
        data.kunde.name = list.name = 'Ada ' + i;
        for (let j = 0; j < builds.length; j++) {
          const id = i % 2 ? builds.length - j - 1 : j;
          let input = source;
          if (mode === 'fresh') input = source.slice();
          if (mode === 'new') {
            // a zip comment of 8 digits
            input = new Uint8Array(source.length + 8);
            input.set(source);
            input.set(new TextEncoder().encode(String(1e7 + i * 2 + j)), source.length);
            input[source.length - 2] = 8;
          }
          const start = performance.now();
          await builds[id].renderDeck(
            input,
            name === 'flow' ? list : data,
            opts,
          );
          const elapsed = performance.now() - start;
          if (i >= 0) times[id].push(elapsed);
        }
      }
      const medians = times.map((a) => a.sort((a, b) => a - b)[20]);
      const saving =
        builds.length === 2
          ? ' (' + (100 - (100 * medians[1]) / medians[0]).toFixed(1) + '%)'
          : '';
      log(
        name +
          ' ' +
          mode.padEnd(8) +
          medians.map((x) => x.toFixed(2)).join(' → ') +
          saving,
      );
    }
  }
  log('Done');
}

const scripts = existsSync(dir + '/baseline.js')
  ? '<script src="baseline.js"></script>'
  : '';
const args = JSON.stringify([decks, fonts, read('media/test.png')]);
writeFileSync(
  dir + '/bench.html',
  '<!doctype html><meta charset="utf-8"><title>renderDeck benchmark</title><pre></pre>' +
    scripts +
    '<script src="candidate.js"></script><script>(' +
    measure +
    ')(...' +
    args +
    ').catch(e => globalThis.document.querySelector("pre").textContent += e.stack)</script>',
);

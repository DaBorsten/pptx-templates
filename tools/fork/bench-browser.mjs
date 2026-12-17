// Run after bun run build. To compare two builds, first run this script
// with --baseline on the old build, then without it on the new build.
// Open __tests__/browser-output/bench.html locally in the same browser.
// For the flow case run bun run test __tests__/browser-bundle.test.ts first.
import { build } from 'esbuild';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';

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
  log('Median renderDeck (ms), 21 samples after 3 warm-ups');
  log(builds.length === 2 ? 'Baseline → candidate (time saved)' : 'Candidate');
  decks['30 slides'] = decks.TemplateLogic;
  for (const [name, encoded] of Object.entries(decks)) {
    const source = bytes(encoded);
    const opts =
      name === '30 slides'
        ? { ...options, slides: Array(10).fill([1, 2, 3]).flat() }
        : options;
    for (const reuse of [false, true]) {
      const times = builds.map(() => []);
      for (let i = -3; i < 21; i++) {
        data.kunde.name = list.name = 'Ada ' + i;
        for (let j = 0; j < builds.length; j++) {
          const id = i % 2 ? builds.length - j - 1 : j;
          const input = reuse ? source : source.slice();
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
      const medians = times.map((a) => a.sort((a, b) => a - b)[10]);
      const saving =
        builds.length === 2
          ? ' (' + (100 - (100 * medians[1]) / medians[0]).toFixed(1) + '%)'
          : '';
      log(
        name +
          (reuse ? ' reused  ' : ' fresh   ') +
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

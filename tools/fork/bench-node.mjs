// Times renderDeck of the build in dist/ under Node (bun run build first).
// To compare two builds, copy the old dist/ to a folder inside the repo
// that git ignores and pass it:
//   node tools/fork/bench-node.mjs node_modules/.cache/base-dist
// For the flow case run bun run test __tests__/browser-bundle.test.ts first.
import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const require = createRequire(import.meta.url);
const builds = [...process.argv.slice(2), 'dist'].map(
  (dir) => require(resolve(dir, 'index.js')).renderDeck,
);

const fonts = ['LiberationSans-Regular.ttf', 'LiberationSans-Bold.ttf'].map(
  (name) => ({ name, data: readFileSync('__tests__/fonts/' + name) }),
);
const options = {
  fonts,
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
  logo: readFileSync('__tests__/media/test.png'),
  items: Array.from({ length: 40 }, (_, i) => ({
    title: i + 1 + '. Entry',
    text: 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. '
      .repeat(2)
      .slice(0, 40 + ((i * 37) % 160))
      .trim(),
  })),
};

const template = (name) => '__tests__/pptx-templates/' + name + '.pptx';
const flow = '__tests__/pptx-output/browser-bundle-template.pptx';
const cases = [
  ['TemplateLogic', template('TemplateLogic'), data],
  ['SlideWithImages', template('SlideWithImages'), data],
  ['SlideWithCharts', template('SlideWithCharts'), data],
  ['SlideWithTables', template('SlideWithTables'), data],
  ...(existsSync(flow) ? [['flow', flow, list]] : []),
  [
    '30 slides',
    template('TemplateLogic'),
    data,
    { slides: Array(10).fill([1, 2, 3]).flat() },
  ],
];

console.warn = () => undefined; // flow(): Calibri is not installed
const SAMPLES = 41;
const median = (a) => a.sort((x, y) => x - y)[a.length >> 1];
const report = (label, times) => {
  const ms = times.map(median);
  const saved =
    ms.length > 1 ? `  ${(100 - (100 * ms.at(-1)) / ms[0]).toFixed(0)} %` : '';
  console.log(label.padEnd(26), ms.map((x) => x.toFixed(2)).join(' -> '), saved);
};

console.log(`Node ${process.version}, median ms of ${SAMPLES} renders`);
for (const [name, file, values, extra] of cases) {
  const bytes = readFileSync(file);
  // "new": a template never rendered before, its bytes differ every time
  const inputs = {
    path: () => file,
    buffer: () => bytes,
    new: (i) => {
      const copy = Buffer.concat([bytes, Buffer.from(String(i).padStart(8))]);
      copy.writeUInt16LE(8, bytes.length - 2); // zip comment
      return copy;
    },
  };
  for (const [kind, input] of Object.entries(inputs)) {
    const times = builds.map(() => []);
    for (let i = -15; i < SAMPLES; i++) {
      values.name = 'Ada ' + i;
      for (let j = 0; j < builds.length; j++) {
        const id = i % 2 ? builds.length - j - 1 : j;
        const pptx = input(i + 100);
        const start = performance.now();
        await builds[id](pptx, values, { ...options, ...extra });
        if (i >= 0) times[id].push(performance.now() - start);
      }
    }
    report(`${name}, ${kind}`, times);
  }
}

import fs from 'fs';
import os from 'os';
import path from 'path';
import { runCli } from '../src/extensions/cli';
import {
  lintTemplate,
  templateDataSkeleton,
  templateDataUsage,
} from '../src/index';
import type { JsonSchema } from '../src/index';
import { deck, partXml, shape } from './helpers/lint-deck';

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'audit-flow-'));
});
afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

const run = async (...args: string[]) => {
  let stdout = '';
  let stderr = '';
  const code = await runCli(args, {
    stdout: (t) => (stdout += t),
    stderr: (t) => (stderr += t),
  });
  return { code, stdout, stderr };
};
const at = (...parts: string[]) => path.join(dir, ...parts);

describe('usage with a schema that refers to itself', () => {
  const tree = (refs: string[]): JsonSchema => ({
    type: 'object',
    properties: { root: { $ref: '#/$defs/node' } },
    $defs: {
      node: {
        type: 'object',
        properties: {
          name: { type: 'string' },
          ...Object.fromEntries(refs.map((r) => [r, { $ref: '#/$defs/node' }])),
        },
      },
    },
  });

  test('takes no longer with several references, at any depth', async () => {
    const depth = 25;
    const read = `root${'.left'.repeat(depth)}.name`;
    const pptx = await deck([shape('T', [[`{{${read}}}`]])]);
    const schema = tree(['left', 'right', 'parent', 'next', 'child']);
    const started = Date.now();
    const usage = await templateDataUsage(pptx, { schema });
    expect(Date.now() - started).toBeLessThan(2000);
    expect(usage.used.map((u) => u.path)).toEqual([read]);
    expect(usage.missing).toEqual([]);
    expect(usage.unused).toContain('root.name');
    expect(usage.unused).toContain('root.left.right');
    expect(usage.unused).toContain(`root${'.left'.repeat(depth)}.right`);
  });

  test('a branch that is the schema itself adds nothing', async () => {
    const pptx = await deck([shape('T', [['{{root.name}}']])]);
    const schema = tree(['left']);
    const self = { $ref: '#/$defs/node' };
    schema.$defs.node.anyOf = [self, self, self];
    const started = Date.now();
    const usage = await templateDataUsage(pptx, { schema });
    expect(Date.now() - started).toBeLessThan(2000);
    expect(usage.unused).toEqual(['root.left']);
  });

  test('a definition used twice counts in both places', async () => {
    const pptx = await deck([shape('T', [['{{bill.city}} {{ship.street}}']])]);
    const address = { $ref: '#/$defs/address' };
    const usage = await templateDataUsage(pptx, {
      schema: {
        type: 'object',
        properties: { bill: address, ship: address, all: { type: 'array', items: address } },
        $defs: {
          address: {
            type: 'object',
            properties: { street: { type: 'string' }, city: { type: 'string' } },
          },
        },
      },
    });
    expect(usage.unused).toEqual(['bill.street', 'ship.city', 'all']);
  });
});

describe('patterns on the command line (cmd and PowerShell pass them on)', () => {
  beforeEach(async () => {
    fs.mkdirSync(at('decks', 'sub'), { recursive: true });
    fs.writeFileSync(at('decks', 'a.pptx'), await deck([shape('T', [['{{user.name}}']])]));
    fs.writeFileSync(at('decks', 'b.pptx'), await deck([shape('T', [['{{user.mail}}']])]));
    fs.writeFileSync(at('decks', '~$a.pptx'), 'owner');
    fs.writeFileSync(at('decks', 'notes.txt'), 'x');
    fs.writeFileSync(at('decks', 'sub', 'c.pptx'), await deck([shape('T', [['{{IF x}}']])]));
  });

  test('lint and usage read every deck that matches', async () => {
    expect(await run('lint', at('decks', '*.pptx'))).toEqual({
      code: 0,
      stdout: 'No problems found in 2 file(s)\n',
      stderr: '',
    });
    expect((await run('lint', at('*', '**', '*.pptx'))).code).toBe(1);
    const usage = await run('usage', '--json', at('decks', '*.pptx').replace(/\\/g, '/'));
    expect(Object.keys(JSON.parse(usage.stdout).files)).toHaveLength(2);
  });

  test('relative patterns', async () => {
    const relative = path.relative(process.cwd(), dir);
    if (path.isAbsolute(relative)) return; // another drive
    expect((await run('lint', path.join(relative, 'decks', '?.pptx'))).code).toBe(2);
    expect((await run('lint', path.join(relative, 'decks', '*.pptx'))).code).toBe(0);
  });

  test('init reads every deck that matches', async () => {
    const { code, stdout } = await run('init', at('decks', '*.pptx'));
    expect(code).toBe(0);
    expect(JSON.parse(stdout)).toEqual({ user: { name: 'user.name', mail: 'user.mail' } });
  });

  test('braces are part of the name', async () => {
    fs.mkdirSync(at('a{1}'));
    fs.copyFileSync(at('decks', 'a.pptx'), at('a{1}', 'x.pptx'));
    expect((await run('lint', at('a{1}', '*.pptx'))).code).toBe(0);
  });

  test('no match is an error that names the pattern, and claims nothing', async () => {
    const { code, stdout, stderr } = await run('lint', at('decks', 'x*.pptx'));
    expect(code).toBe(2);
    expect(stdout).toBe('');
    expect(stderr).toContain('x*.pptx');
  });

  test('a deck that cannot be read is not counted as checked', async () => {
    const { code, stdout } = await run('lint', at('decks', 'a.pptx'), at('decks', 'notes.txt'));
    expect(code).toBe(2);
    expect(stdout).toBe('No problems found in 1 file(s)\n');
  });

  test('--watch picks up a new deck that matches', async () => {
    const controller = new AbortController();
    let stdout = '';
    const done = runCli(['lint', '--watch', at('decks', '*.pptx')], {
      stdout: (t) => (stdout += t),
      stderr: (t) => (stdout += t),
      signal: controller.signal,
      watchTiming: { debounceMs: 50, retries: 3, retryDelayMs: 50 },
    });
    const waitFor = async (text: string) => {
      const deadline = Date.now() + 8000;
      while (!stdout.includes(text)) {
        if (Date.now() > deadline) throw new Error(`no "${text}" in:\n${stdout}`);
        await new Promise((r) => setTimeout(r, 20));
      }
    };
    try {
      await waitFor('No problems found in 2 file(s)');
      await waitFor('Watching 2 file(s)');
      fs.copyFileSync(at('decks', 'a.pptx'), at('decks', 'new.pptx'));
      await waitFor('No problems found in 3 file(s)');
    } finally {
      controller.abort();
    }
    expect(await done).toBe(0);
  }, 20000);
});

describe('init keeps the numbers of an existing file', () => {
  test('digits JavaScript cannot hold are written back as they are', async () => {
    const pptx = at('a.pptx');
    fs.writeFileSync(pptx, await deck([shape('T', [['{{user.id}} {{user.mail}} {{user.list}}']])]));
    const file = at('data.json');
    fs.writeFileSync(
      file,
      '{"user":{"id":12345678901234567890,"neg":-9007199254740993,"price":1.50,' +
        '"text":"12345678901234567890 \\" 007","list":[0.12345678901234567891, 1]}}',
    );
    expect((await run('init', pptx, '-o', file)).code).toBe(0);
    expect(fs.readFileSync(file, 'utf8').replace(/\s/g, '')).toBe(
      '{"user":{"id":12345678901234567890,"neg":-9007199254740993,"price":1.50,' +
        '"text":"12345678901234567890\\"007","list":[0.12345678901234567891,1],"mail":"user.mail"}}',
    );
  });

  test('a number that is no JSON is still an error, and the file untouched', async () => {
    const pptx = at('a.pptx');
    fs.writeFileSync(pptx, await deck([shape('T', [['{{user.mail}}']])]));
    fs.writeFileSync(at('data.json'), '{"id": 007}');
    expect((await run('init', pptx, '-o', at('data.json'))).code).toBe(2);
    expect(fs.readFileSync(at('data.json'), 'utf8')).toBe('{"id": 007}');
  });
});

test('JSON files may start with a byte order mark', async () => {
  const BOM = '\ufeff';
  fs.writeFileSync(at('a.pptx'), await deck([shape('T', [['{{user.name}}']])]));
  fs.writeFileSync(at('data.json'), `${BOM}{"user":{"name":"Ada"}}`);
  fs.writeFileSync(
    at('schema.json'),
    `${BOM}{"type":"object","properties":{"user":{"type":"object"}}}`,
  );
  fs.writeFileSync(
    at('config.json'),
    `${BOM}{"templates":[{"files":"a.pptx","data":"data.json"}]}`,
  );
  const clean = { code: 0, stdout: 'No problems found in 1 file(s)\n', stderr: '' };
  expect(await run('lint', at('a.pptx'), '--data', at('data.json'))).toEqual(clean);
  expect(await run('lint', at('a.pptx'), '--schema', at('schema.json'))).toEqual(clean);
  expect(await run('lint', '--config', at('config.json'))).toEqual(clean);
  const init = await run('init', at('a.pptx'), '-o', at('data.json'));
  expect(init.stdout).toContain('up to date');
});

describe('lint and usage with schemas in several parts', () => {
  const address = (...names: string[]): JsonSchema => ({
    type: 'object',
    properties: {
      address: {
        type: 'object',
        properties: Object.fromEntries(names.map((n) => [n, { type: 'string' }])),
      },
      lines: {
        type: 'array',
        items: { type: 'object', properties: { [names[0]]: { type: 'string' } } },
      },
    },
  });
  const $ref = '#/$defs/base';
  const extension = address('zip');
  const variants: [string, JsonSchema][] = [
    ['allOf', { allOf: [{ $ref }, extension] }],
    ['allOf, the other way round', { allOf: [extension, { $ref }] }],
    ['anyOf', { anyOf: [{ $ref }, extension] }],
    ['oneOf', { oneOf: [extension, { $ref }] }],
    ['own properties and allOf', { ...extension, allOf: [{ $ref }] }],
    ['keywords beside $ref', { $ref, properties: extension.properties }],
  ];

  test.each(variants)('%s: only what no part allows is reported', async (_name, order) => {
    const tags = ['{{order.address.city}}', '{{order.address.zip}}', '{{order.address.typo}}'];
    const list = ['{{FOR l IN order.lines}}', '{{l.city}}', '{{l.zip}}', '{{l.typo}}', '{{END-FOR}}'];
    const pptx = await deck([shape('T', [...tags, ...list].map((t) => [t]))]);
    const schema: JsonSchema = {
      type: 'object',
      properties: { order },
      $defs: { base: address('city') },
    };
    const { issues } = await lintTemplate(pptx, { schema });
    expect(issues.map((i) => i.tag)).toEqual(['{{order.address.typo}}', '{{l.typo}}']);
    const { missing } = await templateDataUsage(pptx, { schema });
    expect(missing.map((m) => m.path)).toEqual(['order.address.typo', 'order.lines[].typo']);
  });

  test('a schema that refers to itself in its branches ends', async () => {
    const self = { $ref: '#/$defs/node' };
    const node: JsonSchema = {
      ...self,
      type: 'object',
      properties: { next: { anyOf: [self, self] }, name: { type: 'string' } },
      allOf: [self, self],
      anyOf: [self, self],
    };
    // through a second definition, so that the $ref has a target
    const schema: JsonSchema = {
      type: 'object',
      properties: { root: self },
      $defs: { node: { ...node, $ref: '#/$defs/other' }, other: { type: 'object', properties: { code: { type: 'string' } }, allOf: [self, self] } },
    };
    const pptx = await deck([
      shape('T', [[`{{root${'.next'.repeat(20)}.name}}`], [`{{root${'.next'.repeat(20)}.typo}}`]]),
    ]);
    const start = Date.now();
    const { issues } = await lintTemplate(pptx, { schema });
    const usage = await templateDataUsage(pptx, { schema });
    expect(Date.now() - start).toBeLessThan(2000);
    expect(issues).toHaveLength(1);
    expect(usage.missing).toHaveLength(1);
  });
});

test.each([
  ['flow(flowContinue(items), 1)'],
  ['flowContinue(items)'],
  ['items.slice(0, 3)'],
  ['flow(items.slice(1))'],
])('FOR … IN %s: entries are those of the list', async (list) => {
  const loop = (tag: string) =>
    deck([shape('T', [[`{{FOR p IN ${list}}}`], [tag], ['{{END-FOR}}']])]);
  const { data } = await templateDataSkeleton(await loop('{{p.cost.toFixed(1)}}'));
  expect(data).toEqual({ items: [{ cost: 1 }] });
  const { issues } = await lintTemplate(await loop('{{p.typo}}'), { data });
  expect(issues.map((i) => i.rule)).toEqual(['unknown-property']);
});

test('tags split over runs are found in layouts and masters', async () => {
  const split = [shape('L', [['{{na', 'me}}'], ['{{a'], ['b}}']])];
  const pptx = await deck([shape('T', [['x']])], {
    'ppt/slideLayouts/slideLayout2.xml': partXml('sldLayout', split[0]),
    'ppt/slideMasters/slideMaster1.xml': partXml('sldMaster', split[0]),
  });
  const { issues } = await lintTemplate(pptx);
  expect(issues.map((i) => [i.part, i.tag])).toEqual([
    ['ppt/slideLayouts/slideLayout2.xml', '{{name}}'],
    ['ppt/slideMasters/slideMaster1.xml', '{{name}}'],
  ]);
});

describe('init', () => {
  const template = () => deck([shape('T', [['{{name}}']])]);
  const project = async (data: string) => {
    fs.mkdirSync(at('project'));
    fs.writeFileSync(at('project', 'deck.pptx'), await template());
    fs.writeFileSync(
      at('project', 'pptx-templates.json'),
      JSON.stringify({ templates: [{ files: 'deck.pptx', data }] }),
    );
    return at('project', 'pptx-templates.json');
  };

  test('does not leave the config folder through a link', async () => {
    const config = await project('linked/data.json');
    fs.mkdirSync(at('outside'));
    fs.symlinkSync(at('outside'), at('project', 'linked'), 'junction');
    const refused = await run('init', '--config', config);
    expect(refused).toMatchObject({ code: 2, stdout: '' });
    expect(refused.stderr).toContain("outside the config's folder");
    expect(fs.readdirSync(at('outside'))).toEqual([]);

    // a link that stays inside works
    fs.unlinkSync(at('project', 'linked'));
    fs.mkdirSync(at('project', 'real'));
    fs.symlinkSync(at('project', 'real'), at('project', 'linked'), 'junction');
    expect((await run('init', '--config', config)).code).toBe(0);
    expect(JSON.parse(fs.readFileSync(at('project', 'real', 'data.json'), 'utf8'))).toEqual({ name: 'name' });
  });

  test('refuses --out when the config of the folder names the files', async () => {
    await project('data.json');
    const cwd = process.cwd();
    process.chdir(at('project'));
    try {
      const { code, stderr } = await run('init', '--out', 'new.json');
      expect(code).toBe(2);
      expect(stderr).toContain('--out needs a .pptx file');
      expect(fs.readdirSync('.').sort()).toEqual(['deck.pptx', 'pptx-templates.json']);
    } finally {
      process.chdir(cwd);
    }
  });
});

test('delimiters may start with a dash, options are no values', async () => {
  fs.writeFileSync(at('t.pptx'), await deck([shape('T', [['<!--name-->']])]));
  const tags = ['--opening-tag', '<!--', '--closing-tag', '-->'];
  expect(await run('init', at('t.pptx'), ...tags)).toMatchObject({ code: 0, stdout: '{\n  "name": "name"\n}\n' });
  expect((await run('usage', at('t.pptx'), ...tags)).stdout).toContain('name');
  // render gets past its arguments: the data file is what is missing
  const render = await run('render', at('t.pptx'), '--data', at('none.json'), '-o', at('o.pptx'), ...tags);
  expect(render.stderr).toContain('Cannot read data');
  for (const args of [['--opening-tag', '--closing-tag', '-->'], ['--closing-tag'], ['--data', '--watch']]) {
    expect((await run('lint', at('t.pptx'), ...args)).stderr).toContain(`${args[0]} needs a value`);
  }
});

test('render refuses to overwrite its data and helpers files', async () => {
  fs.copyFileSync(`${__dirname}/pptx-templates/EmptySlide.pptx`, at('t.pptx'));
  fs.writeFileSync(at('d.json'), '{}');
  fs.writeFileSync(at('h.js'), 'module.exports = {};');
  const render = (out: string) =>
    run('render', at('t.pptx'), '--data', at('d.json'), '--helpers', at('h.js'), '-o', out);
  for (const [name, what] of [['d.json', '--data'], ['h.js', '--helpers'], ['t.pptx', 'template']]) {
    const before = fs.readFileSync(at(name));
    const { code, stderr } = await render(`${dir}/./${name}`);
    expect(code).toBe(2);
    expect(stderr).toContain(`--out must not be the ${what}`);
    expect(fs.readFileSync(at(name)).equals(before)).toBe(true);
  }
});

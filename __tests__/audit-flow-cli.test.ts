import fs from 'fs';
import os from 'os';
import path from 'path';
import { runCli } from '../src/extensions/cli';
import { templateDataUsage } from '../src/index';
import type { JsonSchema } from '../src/index';
import { deck, shape } from './helpers/lint-deck';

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

import { spawnSync } from 'child_process';
import path from 'path';
import { TemplateExpression } from '../src/extensions/template-logic/expression';

/* The limits of one expression, and optional chaining. */

const evaluate = (source: string, data: Record<string, unknown> = {}) =>
  new TemplateExpression(source).evaluate({
    lookup: (name) =>
      Object.prototype.hasOwnProperty.call(data, name)
        ? { found: true, value: data[name] }
        : { found: false },
  });

/** Evaluates in a process of its own: without a limit these never end. */
const isolated = (use: string) =>
  spawnSync(
    process.execPath,
    [
      '-r',
      require.resolve('ts-node/register/transpile-only'),
      '-e',
      `const { TemplateExpression } = require('./src/extensions/template-logic/expression');
       const l = 'x'.repeat(2000).split('');
       const evaluate = (source) => new TemplateExpression(source).evaluate({
         lookup: (name) => ({ found: true, value: { l }[name] }),
       });
       (async () => { ${use} })().then(
         () => console.log('done'),
         (error) => console.log(error.message),
       );`,
    ],
    { cwd: path.join(__dirname, '..'), encoding: 'utf-8', timeout: 20_000 },
  ).stdout;

const LOOP = 'l.map(a => l.map(b => l.map(c => 1).length).length).length';

describe('functions called after the expression that made them', () => {
  test('toString keeps the step budget', () => {
    expect(isolated(`String(evaluate("({ toString: () => ${LOOP} + '' })"))`)).toMatch(
      /More than 1000000 evaluation steps/,
    );
  }, 30_000);

  test('a callback kept by the data keeps the step budget', () => {
    expect(isolated(`await Promise.resolve(); evaluate("() => ${LOOP}")()`)).toMatch(
      /More than 1000000 evaluation steps/,
    );
  }, 30_000);

  test('no object of a template is awaited like a promise', () => {
    expect(
      isolated(
        'await evaluate("(f => f(f))(f => ({ then: r => r(f(f)) }))")',
      ),
    ).toMatch(/"then" is not allowed/);
    // one made by a helper of the data
    expect(() =>
      evaluate(`Object.fromEntries([['then', r => 1]])`, { Object }),
    ).toThrow(/"then" is not allowed/);
  }, 30_000);

  test('promises and callbacks of the data still work', async () => {
    const later = async (fn: (n: number) => number) => {
      await Promise.resolve();
      return fn(2);
    };
    await expect(evaluate('later(n => n * factor)', { later, factor: 3 })).resolves.toBe(6);
    expect(evaluate(`({ then: 'text' }).then`)).toBe('text');
  });
});

describe('native calls are charged for their work', () => {
  const nested = (levels: number) =>
    `(f => ${'f('.repeat(levels)}[1, 1]${')'.repeat(levels)})(a => [a, a])`;

  test.each([
    [`${nested(25)} == 'x'`],
    [`${nested(25)}.flat(99).length`],
    [`${nested(25)}.join('').length`],
    [`'x'.includes(${nested(25)})`],
    [`({ a: 1 })[${nested(25)}]`],
  ])('lists inside lists are not written out: %#', (source) => {
    const start = Date.now();
    expect(() => evaluate(source)).toThrow(/characters or list items/);
    expect(Date.now() - start).toBeLessThan(1000);
  });

  test('a text search', () => {
    expect(() =>
      evaluate(
        `'a'.repeat(100000).includes('a'.repeat(1000) + 'b' + 'a'.repeat(50000))`,
      ),
    ).toThrow(/evaluation steps/);
    expect(() =>
      evaluate(
        `['a'.repeat(1000) + 'b' + 'a'.repeat(50000)].map(''.indexOf, 'a'.repeat(100000))`,
      ),
    ).toThrow(/evaluation steps/);
  });

  test('a search in a list', () => {
    const list = Array.from({ length: 1_000_000 }, () => 1);
    const calls = Array.from({ length: 300 }, (_, i) => i);
    expect(() =>
      evaluate('calls.map(i => list.indexOf(0))', { list, calls }),
    ).toThrow(/evaluation steps/);
  });

  test.each([
    `l.findIndex(''.endsWith, 'x')`,
    // charged for the whole list, also if they stop early (a fast test)
    'l.find(isFinite)',
    'l.some(isFinite)',
    'l.every(isNaN)',
    'l.reduceRight(isNaN, 1)',
  ])('a list read by a native callback: %s', (call) => {
    const l = Array.from({ length: 1_000_000 }, () => '1');
    const calls = Array.from({ length: 300 }, (_, i) => i);
    expect(() => 
      evaluate(`calls.map(i => ${call})`, { l, calls, isFinite, isNaN }),
    ).toThrow(/evaluation steps/);
  });

  // the callback gets the list as its third argument and writes it out
  test('a list written out by a native callback', () => {
    const l = Array.from({ length: 30_000 }, () => '1');
    expect(() => evaluate(`l.every(''.concat, 'x')`, { l })).toThrow(
      /More than \d+ (characters|evaluation steps)/,
    );
  });

  // 300 calls read more than the budget, whichever way they do it
  test.each([
    'l.values().next()',
    'l.keys().next()',
    '(x => 1)(l)',
    'isNaN(l) && 1',
    'buf.every(isFinite)',
    'buf.findIndex(isNaN)',
    'map.keys().next()',
    'set.forEach(isNaN)',
    '[isNaN].map(set.forEach, set)',
    's.trim()',
    '+s',
    `s == '1'`,
    's === t',
    's.startsWith(t)',
    'isFinite(s)',
  ])('every way to read a large value: %s', (call) => {
    const l = Array.from({ length: 1_000_000 }, () => 1);
    const [s, t] = [' '.repeat(1_000_000), ' '.repeat(1_000_000)];
    const buf = Buffer.alloc(1_000_000);
    const calls = Array.from({ length: 300 }, (_, i) => i);
    const set = new Set(l.map((_, i) => i));
    const map = new Map(l.map((_, i) => [i, i]));
    const data = { l, s, t, buf, map, set, calls, isFinite, isNaN };
    expect(() => evaluate(`calls.map(i => ${call})`, data)).toThrow(
      /evaluation steps|characters or list items/,
    );
  });

  test.each([
    `(a => a.every(''.concat, []))(${nested(25)})`,
    `(a => ({ c: ''.startsWith }).c(a))(${nested(25)})`,
    `(a => [1].map(''.trim, a))(${nested(25)})`,
  ])('lists inside lists, whatever a text method is called on: %#', (source) => {
    const start = Date.now();
    expect(() => evaluate(source)).toThrow(/characters or list items/);
    expect(Date.now() - start).toBeLessThan(1000);
  });

  test('reading single characters of a long text stays cheap', () => {
    const s = 'x'.repeat(1_000_000);
    const calls = Array.from({ length: 1000 }, (_, i) => i);
    expect(
      evaluate(`calls.map(i => s.charAt(i) + s.slice(i, i + 1)).join('').length`, {
        s,
        calls,
      }),
    ).toBe(2000);
  });

  test('reading single items of a long list stays cheap', () => {
    const l = Array.from({ length: 1_000_000 }, () => '1');
    const calls = Array.from({ length: 1000 }, (_, i) => i);
    expect(
      evaluate('calls.map(i => l.at(i) + l.slice(i, i + 1)).length', {
        l,
        calls,
      }),
    ).toBe(1000);
  });

  test('looking up a key in a large map or set stays cheap', () => {
    const keys = Array.from({ length: 100_000 }, (_, i) => i);
    const data = {
      map: new Map(keys.map((key) => [key, key])),
      set: new Set(keys),
      calls: keys.slice(0, 10_000),
    };
    expect(
      evaluate('calls.filter(i => set.has(i) && map.get(i) === i).length', data),
    ).toBe(10_000);
  });

  test('a list method needs a list, not an object with a length', () => {
    expect(() =>
      evaluate('({ find: [].indexOf, length: 1e6 }).find(1)'),
    ).toThrow(/not a list/);
    expect(() => evaluate('[1].map([].includes, ({ length: 1e6 }))')).toThrow(
      /not a list/,
    );
  });

  test('ordinary calls work as before', () => {
    const people = Array.from({ length: 10_000 }, (_, i) => ({
      name: `Person ${i}`,
      tags: ['a', 'b'],
    }));
    expect(
      evaluate(
        `people.filter(p => p.name.includes('99') && p.tags.includes('b')).length`,
        { people },
      ),
    ).toBeGreaterThan(100);
    expect(evaluate(`[[1, [2]], [3]].flat().concat([4], 5).join('-')`)).toBe(
      '1-2-3-4-5',
    );
    expect(evaluate(`'a,b'.split(',').map(''.concat, 'x')`)).toEqual([
      'xa0a,b',
      'xb1a,b',
    ]);
    expect(evaluate(`'a-b-a'.replace('a', x => x + '!').replaceAll('-', '')`)).toBe(
      'a!ba',
    );
    expect(evaluate(`'ab'.padStart(4, '.') + 'ab'.repeat('2') + 'a b'.split()`)).toBe(
      '..abababa b',
    );
    expect(evaluate('bytes.toString()', { bytes: new Uint8Array([1, 2]) })).toBe(
      '1,2',
    );
  });
});

test('a skipped optional chain skips the rest of it', () => {
  const data = { user: null as unknown, list: [{ name: 'ada' }] };
  expect(evaluate('user?.name.toUpperCase()', data)).toBeUndefined();
  expect(evaluate('user?.name.trim().length', data)).toBeUndefined();
  expect(evaluate('user?.names()[0].x()', data)).toBeUndefined();
  expect(evaluate(`user?.name.toUpperCase() ?? 'none'`, data)).toBe('none');
  expect(evaluate('list[0]?.name.toUpperCase()', data)).toBe('ADA');
  expect(() => evaluate('user.name.toUpperCase()', data)).toThrow(
    /Not a function/,
  );
});

test('?. before a digit is a condition', () => {
  expect(evaluate('ok?.5:1', { ok: true })).toBe(0.5);
  expect(evaluate('ok?.5:1', { ok: false })).toBe(1);
});

test('an expression has a length limit', () => {
  expect(() => evaluate(`'${'a'.repeat(10_000)}'`)).toThrow(
    /More than 10000 characters/,
  );
});

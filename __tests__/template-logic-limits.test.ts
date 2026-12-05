import Automizer, { modify, XmlElement } from '../src/index';
import { TemplateExpression } from '../src/extensions/template-logic/expression';
import { tagSyntax } from '../src/extensions/template-logic/commands';

const evaluate = (source: string, data: Record<string, unknown> = {}) =>
  new TemplateExpression(source).evaluate({
    lookup: (name) =>
      Object.prototype.hasOwnProperty.call(data, name)
        ? { found: true, value: data[name] }
        : { found: false },
  });

describe('expression limits', () => {
  test('match/search/matchAll passed as a callback still need a RegExp', () => {
    for (const fn of ['match', 'search', 'matchAll']) {
      expect(() =>
        evaluate(`['(a+)+$'].map(''.${fn}, 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa!')`),
      ).toThrow(/need a RegExp/);
    }
    // a RegExp from the data is still fine as a callback
    expect(evaluate(`[re].map(''.search, 'xab')`, { re: /a/ })).toEqual([1]);
  });

  test('repeat/padStart/padEnd passed as a callback keep the size cap', () => {
    expect(() => evaluate(`[2e8].map(''.repeat, 'ab')`)).toThrow(
      /longer than 1000000/,
    );
    expect(() => evaluate(`[2e8].map(''.padStart, 'x')`)).toThrow(
      /longer than 1000000/,
    );
    expect(evaluate(`[3].map(''.repeat, 'ab')`)).toEqual(['ababab']);
  });

  test('nested callbacks stop at the step budget', () => {
    expect(() =>
      evaluate(
        `'x'.repeat(3000).split('').map(a => 'x'.repeat(3000).split('').map(b => a + b).length)`,
      ),
    ).toThrow(/evaluation steps/);
  });

  test('doubling stops at the output budget before memory runs out', () => {
    expect(() =>
      evaluate(
        `(f => f(f, ''.padStart(1e6)))((f, s) => f(f, s + s))`,
      ),
    ).toThrow(/characters or list items/);
    expect(() =>
      evaluate(`''.padStart(1e6).split('').map(x => ''.padStart(1e6))`),
    ).toThrow(/characters or list items|evaluation steps/);
  });

  test('reflection cannot reach the Function constructor (Object in scope)', () => {
    const find = (name: string, of: string) =>
      `Object.values(Object.getOwnPropertyDescriptor(${of}, '${name}')).find(f => f && f.name === '${name}')`;
    const F = find('constructor', 'Object.getPrototypeOf(x => x)');
    expect(() =>
      evaluate(
        `Object.assign([${F}], { toString: () => 'return process.version' })`,
        { Object },
      ),
    ).toThrow(/Reflection/);
    // the same values found without a descriptor function
    expect(() =>
      evaluate(`list.find(f => f.name === 'Function')`, {
        list: [Function, 1],
      }),
    ).toThrow(/not allowed as a value/);
    expect(() =>
      evaluate(`list.find(f => f.name === 'call')`, {
        list: [Function.prototype.call],
      }),
    ).toThrow(/not allowed as a value/);
    expect(() => evaluate(`Reflect.get(x, 'constructor')`, { Reflect, x: {} })).toThrow(
      /Reflection/,
    );
    // ordinary Object helpers still work
    expect(evaluate(`Object.keys(o).join()`, { Object, o: { a: 1, b: 2 } })).toBe(
      'a,b',
    );
  });

  test('raw repeat/match from a list are refused, not unchecked', () => {
    expect(() =>
      evaluate(`[2e8].map(fns.find(f => f), 'a')`, {
        fns: [String.prototype.repeat],
      }),
    ).toThrow(/not allowed as a value/);
  });

  test('ordinary expressions stay within the budget', () => {
    const items = Array.from({ length: 10_000 }, (_, i) => ({ name: 'n' + i }));
    expect(
      (evaluate(`items.map(i => i.name.toUpperCase()).join(',')`, {
        items,
      }) as string).length,
    ).toBeGreaterThan(50_000);
  });
});

test('the tag pattern stays linear on unclosed opening tags', () => {
  const { pattern } = tagSyntax({});
  const text = '{{ '.repeat(30_000) + '{{name}}';
  const start = Date.now();
  const tags = [...text.matchAll(pattern)].map((m) => m[1]);
  expect(tags).toEqual(['name']);
  expect(Date.now() - start).toBeLessThan(500);
});

test('FOR loops stop at the iteration cap', async () => {
  const automizer = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
  });
  const pres = automizer
    .loadRoot('RootTemplate.pptx')
    .load('TextReplace.pptx')
    .addSlide('TextReplace.pptx', 1, (slide) => {
      slide.modifyElement('setText', [
        (element: XmlElement) =>
          modify.setMultiText([
            {
              paragraph: {},
              textRuns: [
                {
                  text: '{{FOR a IN list}}{{FOR b IN list}}{{FOR c IN list}}.{{END-FOR c}}{{END-FOR b}}{{END-FOR a}}',
                },
              ],
            },
          ])(element),
        modify.renderTemplate({ list: Array.from({ length: 100 }, (_, i) => i) }),
      ]);
    });

  await expect(pres.write('template-logic-limits-for.test.pptx')).rejects.toThrow(
    /More than 200000 FOR iterations/,
  );
});

test('empty delimiters are refused', () => {
  expect(() => tagSyntax({ openingTag: '' })).toThrow(/must not be empty/);
  expect(() => tagSyntax({ closingTag: '' })).toThrow(/must not be empty/);
  expect(() => tagSyntax({ cmdDelimiter: ['', '}'] })).toThrow(/must not be empty/);
});

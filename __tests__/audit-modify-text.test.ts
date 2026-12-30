import Automizer, { modify, XmlElement } from '../src/index';
import { ShapeModificationCallback } from '../src/types/types';
import { expectXml } from './helpers/expect-xml';

/** Regression tests of the audit: text, HTML and MultiText. */

const setText = async (callback: unknown, output: string) => {
  const pres = new Automizer({
    templateDir: `${__dirname}/pptx-templates`,
    outputDir: `${__dirname}/pptx-output`,
    verbosity: 0,
  })
    .loadRoot('RootTemplate.pptx')
    .load('TextReplace.pptx', 'text');
  pres.addSlide('text', 1, (slide) => {
    slide.modifyElement('setText', callback as ShapeModificationCallback);
  });
  await pres.write(output);

  const slide = await expectXml(output, 'ppt/slides/slide2.xml');
  return slide
    .elements('p:sp')
    .find(
      (shape) =>
        shape.getElementsByTagName('p:cNvPr')[0].getAttribute('name') ===
        'setText',
    )
    .getElementsByTagName('p:txBody')[0];
};

test.each([
  ['empty body', modify.htmlToMultiText('<html><body></body></html>')],
  [
    'blank div',
    modify.htmlToMultiText('<html><body><div> </div></body></html>'),
  ],
  ['no paragraphs', modify.setMultiText([])],
])('%s leaves one empty paragraph', async (_, callback) => {
  const txBody = await setText(callback, 'audit-modify-text-empty.test.pptx');

  expect(Array.from(txBody.childNodes).map((node) => node.nodeName)).toEqual([
    'a:bodyPr',
    'a:lstStyle',
    'a:p',
  ]);
  expect(txBody.textContent).toBe('');
});

test('htmlToMultiText skips content a browser does not show', async () => {
  const txBody = await setText(
    modify.htmlToMultiText(
      '<html><head><title>head</title></head><body><style>p{color:red}</style>' +
        '<script>alert(1)</script><p>one<style>b{}</style> two</p>' +
        '<title>title</title></body></html>',
    ),
    'audit-modify-text-hidden.test.pptx',
  );

  expect(txBody.textContent).toBe('one two');
  expect(txBody.getElementsByTagName('a:p')).toHaveLength(1);
});

type Node = string | [string, Record<string, string>?, ...Node[]];

const build = (parent: XmlElement, [tag, attributes, ...children]: Node[]) => {
  const element = parent.ownerDocument.createElement(tag as string);
  Object.entries(attributes ?? {}).forEach(([key, value]) =>
    element.setAttribute(key, value),
  );
  children.forEach((child) =>
    element.appendChild(
      typeof child === 'string'
        ? parent.ownerDocument.createTextNode(child)
        : build(element, child as Node[]),
    ),
  );
  return element;
};

/** Replace the text of the shape by one paragraph with these children. */
const paragraph =
  (...children: Node[]) =>
  (element: XmlElement) => {
    const [first, ...rest] = Array.from(element.getElementsByTagName('a:p'));
    rest.forEach((p) => p.parentNode.removeChild(p));
    first.parentNode.replaceChild(
      build(first, ['a:p', {}, ...children]),
      first,
    );
  };

const run = (text: string, ...rPr: Node[]): Node => [
  'a:r',
  {},
  ...rPr,
  ['a:t', {}, text],
];
const red: Node = ['a:solidFill', {}, ['a:srgbClr', { val: 'FF0000' }]];

const childNames = (element: XmlElement) =>
  Array.from(element.childNodes).map((node) => node.nodeName);

const texts = (txBody: XmlElement) =>
  Array.from(txBody.getElementsByTagName('a:p')).map((p) =>
    Array.from(p.childNodes)
      .map((node) => (node.nodeName === 'a:br' ? '|' : node.textContent))
      .join(''),
  );

test('setText removes line breaks and fields', async () => {
  const breaks = await setText(
    [
      paragraph(run('one'), ['a:br'], run('two'), ['a:br']),
      modify.setText('NEW'),
    ],
    'audit-modify-text-breaks.test.pptx',
  );
  expect(texts(breaks)).toEqual(['NEW']);

  const field = await setText(
    [
      paragraph(
        [
          'a:fld',
          { id: '{B5A2C1D0-0000-4000-8000-000000000001}', type: 'datetime1' },
          ['a:rPr', { sz: '900' }],
          ['a:t', {}, '17.10.2025'],
        ],
        ['a:endParaRPr'],
      ),
      modify.setText('NEW'),
    ],
    'audit-modify-text-field.test.pptx',
  );
  const [p] = Array.from(field.getElementsByTagName('a:p'));
  expect(childNames(p)).toEqual(['a:r', 'a:endParaRPr']);
  expect(p.textContent).toBe('NEW');
  expect(p.getElementsByTagName('a:rPr')[0].getAttribute('sz')).toBe('900');
});

test('setBulletList writes one a:bodyPr and runs before a:endParaRPr', async () => {
  const txBody = await setText(
    [
      paragraph(run('old'), ['a:br'], run('text'), ['a:endParaRPr']),
      modify.setBulletList(['one', ['two']]),
    ],
    'audit-modify-text-bullets.test.pptx',
  );

  expect(childNames(txBody)).toEqual(['a:bodyPr', 'a:lstStyle', 'a:p', 'a:p']);
  expect(texts(txBody)).toEqual(['one', 'two']);
  Array.from(txBody.getElementsByTagName('a:p')).forEach((p) =>
    expect(childNames(p)).toEqual(['a:pPr', 'a:r', 'a:endParaRPr']),
  );
});

test('setMultiText inserts a new text body before a:extLst', async () => {
  const txBody = await setText(
    [
      (element: XmlElement) => {
        const old = element.getElementsByTagName('p:txBody')[0];
        element.replaceChild(build(element, ['p:extLst']), old);
      },
      modify.setMultiText([{ paragraph: {}, text: 'new' }]),
    ],
    'audit-modify-text-no-body.test.pptx',
  );

  expect(childNames(txBody.parentNode as XmlElement)).toEqual([
    'p:nvSpPr',
    'p:spPr',
    'p:txBody',
    'p:extLst',
  ]);
});

test('replaced text takes the style, not its outline, also without a:rPr', async () => {
  const outline: Node = ['a:ln', {}, red];
  const txBody = await setText(
    [
      paragraph(
        run('{{a}}', [
          'a:rPr',
          {},
          outline,
          ['a:latin', { typeface: 'Arial' }],
        ]),
        run('{{b}}'),
      ),
      modify.replaceText(
        ['a', 'b'].map((replace) => ({
          replace,
          by: {
            text: replace,
            style: { color: { type: 'srgbClr' as const, value: '0000FF' } },
          },
        })),
      ),
    ],
    'audit-modify-text-style.test.pptx',
  );

  const [a, b] = Array.from(txBody.getElementsByTagName('a:r'));
  const colors = (element: XmlElement) =>
    Array.from(element.getElementsByTagName('a:srgbClr')).map((color) =>
      color.getAttribute('val'),
    );
  expect(childNames(a.getElementsByTagName('a:rPr')[0])).toEqual([
    'a:ln',
    'a:solidFill',
    'a:latin',
  ]);
  expect(colors(a)).toEqual(['FF0000', '0000FF']);
  expect(childNames(b)).toEqual(['a:rPr', 'a:t']);
  expect(colors(b)).toEqual(['0000FF']);
});

test('a style of false values takes formatting away', async () => {
  const txBody = await setText(
    [
      paragraph(run('{{a}}', ['a:rPr', { u: 'dbl' }])),
      modify.replaceText({
        replace: 'a',
        by: {
          text: 'x',
          style: {
            isUnderlined: false,
            isSuperscript: true,
            isSubscript: false,
          },
        },
      }),
    ],
    'audit-modify-text-false.test.pptx',
  );

  const rPr = txBody.getElementsByTagName('a:rPr')[0];
  expect(rPr.getAttribute('u')).toBe('none');
  expect(rPr.getAttribute('baseline')).toBe('30000');
});

test('replaceText does not replace tags in the inserted data', async () => {
  const txBody = await setText(
    [
      paragraph(run('{{name}}: {{price}}')),
      modify.replaceText([
        { replace: 'name', by: { text: '{{price}} {{secret}}' } },
        { replace: 'price', by: { text: '99' } },
        { replace: 'secret', by: { text: 'HIDDEN' } },
      ]),
    ],
    'audit-modify-text-data-tag.test.pptx',
  );

  expect(txBody.textContent).toBe('{{price}} {{secret}}: 99');
});

test('replaceText takes linear time', async () => {
  const measure = async (count: number) => {
    const durations: number[] = [];
    for (let i = 0; i < 3; i++) {
      const txBody = await setText(
        [
          paragraph(run('text {{a}} '.repeat(count))),
          (element: XmlElement) => {
            const start = performance.now();
            modify.replaceText({ replace: 'a', by: { text: 'x' } })(element);
            durations.push(performance.now() - start);
          },
        ],
        'audit-modify-text-many-tags.test.pptx',
      );
      expect(txBody.textContent).toBe('text x '.repeat(count));
    }
    return Math.min(...durations);
  };

  // Eight times the tags: about 8 if linear, it was about 50
  expect((await measure(2000)) / (await measure(250))).toBeLessThan(25);
}, 120000);

test.each([
  ['Street 1<br/>\n  12345 City', ['Street 1|12345 City']],
  ['a <b> b</b> c', ['a b c']],
  ['a<b> b</b>&#160; c', ['a b\u00A0 c']],
  ['<pre>\n  a  b\n\nc<b>\n d</b>\n</pre>', ['  a  b||c| d']],
])(
  'htmlToMultiText collapses whitespace like a browser: %j',
  async (html, expected) => {
    const txBody = await setText(
      modify.htmlToMultiText(`<html><body>${html}</body></html>`),
      'audit-modify-text-whitespace.test.pptx',
    );

    expect(texts(txBody)).toEqual(expected);
  },
);

test('htmlToMultiText keeps a theme color with its variant', async () => {
  const theme: Node = [
    'a:solidFill',
    {},
    ['a:schemeClr', { val: 'accent4' }, ['a:lumMod', { val: '70000' }]],
  ];
  const txBody = await setText(
    [
      paragraph(run('old', ['a:rPr', {}, ['a:ln', {}, red], theme])),
      modify.htmlToMultiText(
        '<html><body>a<mark>b</mark><span style="color:#00ff00">c</span></body></html>',
      ),
    ],
    'audit-modify-text-theme-color.test.pptx',
  );

  const [a, b, c] = Array.from(txBody.getElementsByTagName('a:rPr'));
  [a, b].forEach((rPr) => {
    const [fill] = Array.from(rPr.getElementsByTagName('a:solidFill'));
    expect(fill.parentNode).toBe(rPr);
    expect(String(fill)).toContain('val="accent4"');
    expect(String(fill)).toContain('<a:lumMod val="70000"/>');
  });
  expect(childNames(b)).toEqual(['a:solidFill', 'a:highlight']);
  expect(c.getElementsByTagName('a:schemeClr')).toHaveLength(0);
  expect(c.getElementsByTagName('a:srgbClr')[0].getAttribute('val')).toBe(
    '00FF00',
  );
});

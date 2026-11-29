# pptx-templates

[![npm version](https://img.shields.io/npm/v/pptx-templates.svg)](https://www.npmjs.com/package/pptx-templates)
[![CI](https://github.com/DaBorsten/pptx-templates/actions/workflows/ci.yml/badge.svg)](https://github.com/DaBorsten/pptx-templates/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/DaBorsten/pptx-templates/blob/main/LICENSE)

**Fill PowerPoint templates with data.** Design the slide in PowerPoint, type
`{{tags}}` into it, and render it from JavaScript or TypeScript.

![A PowerPoint slide split in two: tags such as {{client}} and {{FOR}} on the left, the filled offer on the right](https://raw.githubusercontent.com/DaBorsten/pptx-templates/main/docs/images/readme-hero.webp)

The library edits your .pptx instead of rebuilding it. Fonts, colors,
positions, masters and layouts stay exactly as the designer left them, and the
designer can change the template later without touching your code.

- **Logic in the slide:** values, `IF`/`ELSE`, `FOR` loops over paragraphs and
  table rows, variables, HTML, links and images, all typed in PowerPoint
- **A linter for templates:** finds broken tags and misspelled field names
  before you render
- **Safe expressions:** tags run in a small interpreter, not `eval`, and can't
  reach Node.js
- **Charts, tables and images from code** when a tag is not enough
- TypeScript types included, runs on Node.js 20+ and Bun, MIT licensed

**[Read the documentation →](https://daborsten.github.io/pptx-templates/)**

## Quick start

With npm:

```bash
npm install pptx-templates
```

With Bun:

```bash
bun add pptx-templates
```

Put this into a text box on slide 1 of `templates/Offer.pptx` and format it
however you like:

```text
Offer for {{customer.name}}
{{IF customer.vip}}
Thank you for being a loyal customer.
{{END-IF}}
{{FOR item IN items}}
{{item.name}}: {{item.price.toFixed(2)}} €
{{END-FOR}}
```

Render it:

```ts
import Automizer, { modify } from 'pptx-templates';

const pres = new Automizer({
  templateDir: 'templates',
  outputDir: 'output',
  removeExistingSlides: true,
})
  .loadRoot('Offer.pptx')
  .load('Offer.pptx', 'offer');

const data = {
  customer: { name: 'Ada', vip: true },
  items: [
    { name: 'Apples', price: 1.5 },
    { name: 'Pears', price: 2 },
  ],
};

pres.addSlide('offer', 1, (slide) => {
  // renders every text box and table on the slide
  slide.modify(modify.renderTemplate(data));
});

await pres.write('Offer-Ada.pptx');
```

`output/Offer-Ada.pptx` now reads, with the formatting of your template:

```text
Offer for Ada
Thank you for being a loyal customer.
Apples: 1.50 €
Pears: 2.00 €
```

Call `addSlide` once per record to get one slide per customer, project or month.
Slides from several template files can be mixed into one deck. All tags and
expressions are described in
[Template Logic](https://daborsten.github.io/pptx-templates/template-logic).

**Using quotes in a tag?** PowerPoint turns `'Ada'` into `‘Ada’` as you type.
Render with `modify.renderTemplate(data, { fixSmartQuotes: true })`, or turn the
replacement off:

<details>
<summary>How to turn off smart quotes in PowerPoint</summary>

*File › Options › Proofing › AutoCorrect Options… › AutoFormat As You Type*,
then uncheck *"Straight quotes" with “smart quotes”*.

![PowerPoint dialogs: File, Options, Proofing, AutoCorrect Options, tab AutoFormat As You Type, with the smart quotes checkbox unchecked](https://raw.githubusercontent.com/DaBorsten/pptx-templates/main/docs/images/powerpoint-autocorrect-options.png)

</details>

## How it compares

| | pptx-templates | [PptxGenJS](https://github.com/gitbrent/PptxGenJS) | [pptx-automizer](https://github.com/singerla/pptx-automizer) |
|---|---|---|---|
| Slide design lives in | the .pptx, edited in PowerPoint | your code | the .pptx |
| Text logic | tags in the slide: `IF`, `FOR`, … | your code | a callback per shape, simple `{{tag}}` replacement |
| Repeat table rows from a list | `{{FOR}}` in the row | your code | from code |
| Template linter | yes | no | no |

Pick PptxGenJS when there is no designed template and the code should draw
every slide. Pick `pptx-templates` when someone designs the slides in
PowerPoint and your code only brings the data.

## Check templates before you render

Templates get edited in PowerPoint, often by people who never run the code. The
linter reports what they broke, slide by slide:

```bash
npx pptx-templates lint templates/*.pptx --data example.json
```

```text
Offer.pptx
  slide 1 › "Price"
    error  Unterminated string in template expression "item.price.toFixed(2) + ' €"  (syntax)
    tag: {{item.price.toFixed(2) + ' €}}
                                   ~~~

1 problem(s): 1 error(s), 0 warning(s)
```

It runs in CI, or in watch mode while the deck is open in PowerPoint. See
[Template Linter](https://daborsten.github.io/pptx-templates/template-lint),
which also covers the commands that render a deck or write example data without
any code.

## When tags are not enough

From code you can fill
[charts](https://daborsten.github.io/pptx-templates/charts) and
[tables](https://daborsten.github.io/pptx-templates/tables), swap
[images](https://daborsten.github.io/pptx-templates/images), crop pictures to
[any preset shape](https://daborsten.github.io/pptx-templates/shape-geometry)
and move or resize elements with the
[`modify.*` helpers](https://daborsten.github.io/pptx-templates/helpers).
For shapes that don't exist in any template,
[PptxGenJS is built in](https://daborsten.github.io/pptx-templates/generation).

Using an AI assistant? Point it to
[AI-INSTRUCTOR.md](https://github.com/DaBorsten/pptx-templates/blob/main/AI-INSTRUCTOR.md),
which ships with the npm package.

## Contributing

[Bug reports, ideas](https://github.com/DaBorsten/pptx-templates/issues/new) and
pull requests are welcome. Report security problems as described in the
[security policy](https://github.com/DaBorsten/pptx-templates/blob/main/SECURITY.md).

## Credits and license

A fork of [pptx-automizer](https://github.com/singerla/pptx-automizer), with the
tag syntax of [docx-templates](https://github.com/guigrpa/docx-templates). MIT
licensed.

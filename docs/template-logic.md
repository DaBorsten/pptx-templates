---
title: Template Logic
description: Conditions, loops, variables, HTML and links written directly into slide text, in the style of docx-templates.
---

`modify.renderTemplate` goes further than `replaceText`. You write the logic
straight into the text of your slide, in the style of
[docx-templates](https://github.com/guigrpa/docx-templates), and pass the data
when you build the deck:

```text
Hello {{user.name}}!
{{IF user.orders > 10}}
Thank you for being a loyal customer.
{{ELSE}}
Have a look at our new offers.
{{END-IF}}
{{FOR item IN items}}
{{$idx + 1}}. {{item.name}}: {{item.price.toFixed(2)}} €
{{END-FOR}}
```

```ts
import { modify } from 'pptx-templates';

const data = {
  user: { name: 'Ada', orders: 12 },
  items: [
    { name: 'Apples', price: 1.5 },
    { name: 'Pears', price: 2 },
  ],
  upper: (text: string) => text.toUpperCase(),
};

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  // A single shape (or table) ...
  slide.modifyElement('setText', modify.renderTemplate(data));
});

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  // ... or every shape and table on the slide
  slide.modify(modify.renderTemplate(data));
});
```

## Commands

| Tag | Effect |
|---|---|
| `{{expr}}`, `{{= expr}}`, `{{INS expr}}` | Insert the value. `null`/`undefined` insert nothing, arrays are joined with `, `, and `\n` becomes a line break |
| `{{IF expr}}` … `{{ELSE-IF expr}}` … `{{ELSE}}` … `{{END-IF}}` | Keep the first branch whose condition is truthy |
| `{{FOR item IN expr}}` … `{{END-FOR}}` | Repeat the content for each entry. Inside the loop, `item` and `$item` are the entry and `$idx` is the 0-based index |
| `{{EXEC name = expr; other = expr}}`, `{{! …}}` | Set variables for the rest of the slide. Nothing is inserted |
| `{{ALIAS name command}}` … `{{*name}}` | Define a shorthand for a command, e.g. `{{ALIAS fullName INS user.first + ' ' + user.last}}` |
| `{{HTML expr}}` | Insert HTML as formatted paragraphs (bold, italic, lists, links, …) through the [HTML converter](./text.md) |
| `{{LINK expr}}` | Insert a hyperlink. `expr` is a URL or `({ url, label })`. A number as `url` links to that slide of the output |
| `{{IMAGE expr}}` | Place a picture where the shape is (see [Images](#images)). Needs `slide.modify` |
| `{{HIDE-SLIDE expr}}` | In the speaker notes: `renderDeck` leaves the slide out when `expr` is true (see [Hide Slides](./hide-slide.md)). Anywhere else it is removed and does nothing |

Keywords are case-insensitive. A block can sit inside one paragraph
(`Status: {{IF ok}}fine{{ELSE}}broken{{END-IF}}`) or span paragraphs. A
paragraph that holds nothing but control tags (`IF`, `ELSE`, `END-FOR`,
`EXEC`, `ALIAS`, `HTML`, …) is removed from the output, so you can put each
tag on its own line, as in the example above.

Variables set with `EXEC` are visible in all later tags of the same render
call, also in later shapes, and inside loops they update the variable of the
enclosing scope:

```text
{{EXEC total = 0}}
{{FOR item IN items}}{{! total = total + item.price}}{{END-FOR}}
Total: {{total.toFixed(2)}}
```

A variable that is first set inside a loop exists only for that pass of the
loop. Set it before the loop, as `total` above, to keep its value.

Your `data` is never changed: an `EXEC` that assigns a name from `data`
defines a new variable that hides it.

## Tables

If a block opens in a cell and is not closed in that same cell, it spans
table rows. `{{FOR row IN rows}}` in the first cell and `{{END-FOR}}` in the
last cell of a row repeats that row once per entry. An `IF` placed the same
way keeps or removes the row. A row that holds nothing but control tags is
dropped; its `EXEC`s still run. An `EXEC` before a `FOR` or `IF` that spans
rows runs before it, one behind the `END-FOR` or `END-IF` after it.
`ELSE` cannot span rows. Merged cells (`rowSpan`) are not adjusted,
and the table frame's height is set to the sum of its row heights.

Markers like `{{each:row}}` for `modify.setTable`'s `expand` (nested
tables) are not commands: `renderTemplate` leaves them in the text, so
`setTable` still finds them.

## Images

`{{IMAGE …}}` takes the picture itself or an object like in docx-templates.
The picture can be a `Buffer`, a data URL, or a file path relative to the
`imageRoot` option, so the template needs no code:

```ts
import fs from 'fs';
import { renderDeck } from 'pptx-templates';

await renderDeck('templates/Offer.pptx', {
  vip: true,
  logoVip: fs.readFileSync('images/vip.png'), // a Buffer …
  logoStandard: 'images/standard.png', // … or a path below imageRoot
}, { imageRoot: process.cwd() });
```

```text
{{IF vip}}{{IMAGE logoVip}}{{ELSE}}{{IMAGE logoStandard}}{{END-IF}}
```

The object form adds size, shape and border:

```ts
import fs from 'fs';
import { modify } from 'pptx-templates';

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  // IMAGE writes media files, so it only works through slide.modify()
  slide.modify(
    modify.renderTemplate({
      logo: fs.readFileSync('images/logo.png'),
      photos: ['data:image/jpeg;base64,/9j/4AAQ…'],
    }),
  );
});
```

```text
{{IMAGE ({ data: logo, extension: '.png', width: 4, alt: 'Logo' })}}
{{FOR p IN photos}}{{IMAGE ({ data: p })}}{{END-FOR}}
{{IMAGE ({ data: logo, extension: '.png', shape: 'ellipse', border: { color: '#1f4e79', width: 2 } })}}
```

| Property | Effect |
|---|---|
| `data` | `Buffer`, `ArrayBuffer`, base64 string, data URL (`data:image/png;base64,…`) or file path below `imageRoot` (`images/logo.png`) |
| `extension` | `.png`, `.jpg`, `.jpeg` or `.gif`. Optional: taken from a data URL or path, else from the first bytes of the data |
| `width`, `height` | Size in cm. With only one of them, the other keeps the aspect ratio. Without both, the picture fits into the shape, keeping its aspect ratio |
| `alt` | Alternative text |
| `rotation` | Rotation in degrees, clockwise |
| `shape` | Shape the picture is cropped to: any DrawingML preset, e.g. `'ellipse'`, `'heart'`, `'star5'` (see [Shape Geometry](./shape-geometry.md)). Default `'rect'`, or `'roundRect'` with `cornerRadius` |
| `cornerRadius` | Corner radius on the shorter side: a number in cm, or `'10%'`, `'12px'`, `'4pt'`. At most `'50%'`. Only for `roundRect`, `round1Rect`, `round2SameRect`, `round2DiagRect`, `snipRoundRect` |
| `shapeAdjustments` | Raw adjust values of the shape, e.g. `{ adj: 25000 }`. Win over `cornerRadius` |
| `border` | `{ color, width }`: hex color (`'#1f4e79'`) and width in pt |

PPTX text cannot contain pictures, so the picture is placed **at the shape
that holds the tag**, centered in its frame. Several pictures from one shape,
for example from a `FOR` loop, are placed side by side, each centered in an
equal share of the frame. If no text is left in the shape after rendering,
the shape is removed and only the pictures remain.

- The shape needs its own position and size. Placeholders that inherit
  them from the layout are not supported in the text; write the tag into
  their alt text instead (see below).
- A string that ends in `.png`, `.jpg`, `.jpeg` or `.gif` is a file path
  (base64 has no dot). It is read from `imageRoot` and cannot leave that
  folder; without `imageRoot` it is an error. `null`, `undefined` and `''`
  place nothing.
- `IMAGE` in table cells is not supported.
- Identical images are stored only once in the output.
- `IMAGE` writes a media file, so it needs `slide.modify(modify.renderTemplate(…))`.
  A `modifyElement()` callback cannot add files and rejects with an error.

### Picture placeholders: the tag in the alt text

To fill a picture placeholder of the slide master, for example a circle,
write the tag into the **alt text** of the placeholder on the slide (right
click → *View Alt Text*), not into its text:

```text
{{IMAGE foto}}
```

The picture then fills the placeholder the way a picture inserted in
PowerPoint does:

- It covers the whole shape **without distortion**. A picture with another
  aspect ratio than the placeholder is cropped evenly on both sides
  (`a:srcRect`), so no edge stays empty, also in a circle.
- Position, size and shape stay the ones of the placeholder, inherited
  from the layout. The result is a picture *in the placeholder*: in
  PowerPoint you can still replace it by hand (*Change Picture*), and
  deleting it brings back the empty placeholder.
- **Backup picture:** if the placeholder already holds a picture, the new
  one replaces it. Without a value (`null`, `undefined`, `''`) the backup
  stays. The alt text is removed either way, or set to `alt`.

The same works in the alt text of an empty picture or content placeholder
(it becomes a picture in that placeholder) and of any picture. Every other
shape keeps its text and gets the picture as its fill, cropped the same
way: a shape that is no placeholder, a title or text placeholder, and a
placeholder that already holds text. Tables, charts and groups cannot
take a picture; a tag in their alt text is an error.

The object form takes `alt`, `shape`, `cornerRadius`, `shapeAdjustments`
and `border` as above. `width`, `height` and `rotation` are an error here,
since the shape decides them; `lintTemplate` reports them as well.

An alt text counts as a template only when it holds **nothing but tags,
with an `IMAGE` among them**. Any other alt text stays as it is, so a
description like `Preis {{ in Euro`, `Foto: {{IMAGE foto}}` or `{{name}}`
is not rendered; `lintTemplate` warns about the last two, since their tag
most likely was meant to work. The tags use the configured delimiters
(`openingTag`/`closingTag` or `cmdDelimiter`, see
[Options](#options)), like the text.

Only the alt texts of the template are rendered. An `alt` from the data
(`{{IMAGE ({ data: foto, alt: caption })}}`) is written as it is, also
when it contains tags.

#### Conditions and loops in the alt text

Besides `IMAGE`, these work in the alt text:
`IF`/`ELSE-IF`/`ELSE`/`END-IF`, `FOR`/`END-FOR` and `EXEC`. Any other
tag, or a block that is not closed, is an error. With an `errorHandler`,
the alt text is removed and the shape stays as it is. One shape takes one
picture: if the alt text yields more than one, that is an error. If it
yields none, the backup stays.

```text
{{IF person.foto}}{{IMAGE person.foto}}{{ELSE}}{{IMAGE 'avatar.png'}}{{END-IF}}
```

For a choice between two pictures, the ternary operator is shorter:

```text
{{IMAGE person.foto ? person.foto : 'avatar.png'}}
```

Alt-text tags are rendered after the text of the slide, so variables from
`EXEC` apply. Loop variables of a `FOR` in the text do not, because a
loop in the text repeats paragraphs, not shapes.

In a [`flow()` card](./text-flow.md#cards-one-entry-in-several-text-boxes)
(a group), `flow(list)` in the alt text of a picture or shape gives the
entries of that card, the same as in the text boxes of the card. So each
card shows the picture of its own entry:

```text
{{FOR p IN flow(people, 1)}}{{IMAGE p.foto}}{{END-FOR}}
```

Outside a card, `flow()` in an alt text is an error.

PowerPoint's *Picture (fill)* and *Picture (fit)* placeholders only take
effect when you insert a picture by hand; a generated file stores the crop
itself. The tag always crops as *fill* does.

## Expressions

Expressions support property paths (`a.b`, `a[0]`, `a['key']`, `a?.b`),
string/number/boolean literals, object and array literals
(`({ url: x, label: 'Home' })`, `[1, 2]`), arrow functions
(`items.filter(i => i.active)`, `(a, b) => a - b`), `! - + * / %`,
comparisons, `== != === !==`, `&& || ??` and `cond ? a : b`. You can call
your own functions (passed in `data`) and methods of the values
(`name.toUpperCase()`).

In a string, `\n`, `\t` and `\r` are a line break, a tab and a carriage
return; any other character after a backslash stands for itself (`'it\'s'`),
so `'C:\\temp'` is the text `C:\temp`.
Numbers can be written as `1.5`, `.5` or `1e3`.

A data field named like a command still works in an expression: `{{link + 1}}`
and `{{image ? 'yes' : 'no'}}` are insertions, because a command's code never
starts with an operator. Write `{{= link}}` to insert a field named like a
command followed by something else.

They are evaluated by a small built-in interpreter, not with `eval`, so a
template cannot run arbitrary code: there are no assignments outside `EXEC`,
no `new`, and keys like `constructor`, `prototype` or `__proto__` are
rejected. Names resolve only against your data, `additionalJsContext` and
the variables of the template, never against JavaScript globals. A few calls
are rejected as well:

- `call`, `apply` and `bind`, and the `Function` constructor if the data
  exposes it. They cannot be read either, so not passed on as a callback.
- `match`, `matchAll` and `search` with a string: the string would be compiled
  to a regular expression, and a crafted one blocks the process. Pass a
  `RegExp` in the data, or use `includes`, `indexOf`, `startsWith`. For
  templates you trust, the `allowStringPatterns` option permits string
  patterns.
- `compile` on a `RegExp` from the data, which would rebuild it from a string
  (also permitted by `allowStringPatterns`).
- `repeat`, `padStart` and `padEnd` for more than 1,000,000 characters.
- List methods on an object that is not a list, and text methods on an
  object that is not text.
- A function named `then` in an object of the template, which would make it a
  promise.

These checks also apply when such a method is passed on as a callback
(`list.map(''.match, text)`).

Reflection is refused as well: `Object.getPrototypeOf`,
`Object.setPrototypeOf`, `Object.getOwnPropertyDescriptor(s)`,
`Object.defineProperty`/`defineProperties` and every `Reflect` method, even
if you pass `Object` or `Reflect` in. Other `Object` helpers (`keys`,
`values`, `entries`, `fromEntries`) work. `Object.assign`, `freeze`, `seal`
and `preventExtensions` take only an object or list written in the template,
so they cannot change your data or `Object` itself:
`Object.assign({}, user, { age: 36 })`.

Each evaluation of one expression has a budget: at most 1,000,000 steps
(arrow function bodies included) and at most 20,000,000 characters or list
items in the strings and lists it produces. Functions written in the
template keep this budget when they are called later. Built-in
functions and operators count by the size of the lists, texts, maps and sets they read
(`includes`, `find`, `trim`, `==`, …), 256 items or characters for one step;
so does passing a list to a function. An expression has at most 10,000
characters. One renderer runs at most
200,000 `FOR` iterations in total, nested loops included. Going past a limit
is a render error.

What a deck writes counts against `limits.evaluationOutput` (100 million by
default) as well: inserted text that its expression has not paid for yet, such
as a stored text inserted many times, and what a loop repeats, at 1 per
character and 20 per XML element. Text outside of loops is free.

### Templates you did not write

The interpreter keeps a template away from Node.js, not away from your data.
A template can call every method of every value you pass in, so
`{{items.pop()}}` changes your array and `{{user.delete()}}` calls your
method. renderDeck and `flow()` evaluate a tag more than once, so such a
change can happen several times. Sort a copy with `toSorted` instead of
`sort`. The limits above bound the work per expression and per renderer,
but not the total time of a large deck. For templates from people you do
not trust:

- Pass plain data (JSON-like copies), not model instances, database handles
  or libraries such as lodash.
- Render in a worker or child process with a timeout.

Strings need straight quotes: `'Ada'` (or `"Ada"`). PowerPoint's AutoCorrect
replaces typed quotes with typographic ones (`’Ada’`, `“Ada”`), which are a
syntax error. Switch that off once in *File › Options › Proofing ›
AutoCorrect Options › AutoFormat As You Type › "Straight quotes" with "smart
quotes"*. The [template linter](./template-lint.md) finds tags that already
contain typographic quotes.

As in docx-templates, the `fixSmartQuotes` option replaces typographic
quotes with straight ones before a command is parsed (`“ ” „` → `"`,
`‘ ’ ‚` → `'`). The replacement covers the whole command, including quotes
inside a string: `{{'Ada’s'}}` then becomes `'Ada's'` and fails. Guillemets
(`»Ada«`) are not replaced.

Wrap an object literal in parentheses: `{{LINK ({ url: x })}}`. Without them,
the `}}` of the object closes the tag.

## Async data

`data` can be a Promise, and functions in `data` can return Promises. The
result of every tag is awaited, so `{{FOR p IN loadProjects()}}` works. To use
properties of an async result, store it first:
`{{EXEC user = loadUser()}}{{user.name}}`.

## Options

```ts
import { modify } from 'pptx-templates';

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  slide.modify(
    modify.renderTemplate(
      { price: 2 },
      {
        cmdDelimiter: ['[[', ']]'], // or openingTag / closingTag
        additionalJsContext: {
          money: (n: number) => `${n.toFixed(2)} €`,
        },
        rejectNullish: true,
        errorHandler: (error, command) => `#ERR ${command}`,
      },
    ),
  );
});
```

| Option | Default | Effect |
|---|---|---|
| `openingTag`, `closingTag` | `{{`, `}}` | Tag delimiters |
| `cmdDelimiter` | | docx-templates spelling: one string for both sides (`'+++'`) or `[open, close]` |
| `additionalJsContext` | | Extra helpers and constants. `data` takes precedence |
| `strict` | `false` | Throw on unknown top-level names instead of treating them as `undefined` |
| `allowStringPatterns` | `false` | Let `match`, `matchAll` and `search` take a string pattern (`name.match('^A')`). Only for templates you trust: a crafted pattern can block the process |
| `limits` | see [untrusted input](./browser.md#untrusted-input) | How large a template may be and how much its expressions may compute for a deck; raise a limit or set it to `Infinity` for trusted templates |
| `allowedLinkSchemes` | | Schemes `{{LINK}}` and `<a href>` in `{{HTML}}` may use besides `http`, `https`, `mailto` and `tel`, e.g. `['file']`. See [allowed link schemes](./hyperlinks.md#allowed-link-schemes) |
| `rejectNullish` | `false` | Throw when an insertion is `null` or `undefined` |
| `errorHandler(error, command)` | | Called when a command fails. Its return value is used instead (inserted text, HTML, condition, list, …). For `LINK`, a value that is no valid link is inserted as text; a picture that fails is left out |
| `failFast` | `true` | `false`: keep going and throw one error listing all failed commands at the end |
| `processLineBreaks` | `true` | Turn `\n` in inserted values into line breaks |
| `fixSmartQuotes` | `false` | Replace typographic quotes (`“ ” „ ‘ ’ ‚`) with straight ones before parsing, as in docx-templates |
| `imageRoot` | | Folder that file paths in `{{IMAGE}}` values are read from (`"images/logo.png"`). Paths cannot leave it |
| `fonts` | | Font files or folders that [`flow()`](./text-flow.md) measures text with, searched before the system fonts |
| `flowOverflow` | `'warn'` | `'error'`: throw when entries of [`flow()`](./text-flow.md) fit into none of its text boxes |
| `flowPage` | `0` | Which of the slides a [`flow()`](./text-flow.md) list needs to render (0-based); see `countFlowPages` |
| `onFlowPages` | | Called with the number of slides the `flow()` lists of a slide need |

## Rendering a whole deck

When every slide of a template is filled with the same data, `renderDeck`
saves the `addSlide` loop: it renders the tags of each slide and returns the
new .pptx as a `Buffer`. Masters, layouts and the slide order stay as they
are in the template.

```ts
import fs from 'fs';
import { renderDeck } from 'pptx-templates';

const pptx = await renderDeck(
  'templates/Offer.pptx',
  { customer: { name: 'Ada', vip: true }, items: [] },
  { additionalJsContext: { euro: (n: number) => `${n.toFixed(2)} €` } },
);
fs.writeFileSync('output/Offer-Ada.pptx', pptx);
```

It takes the [options](#options) of `renderTemplate`, plus `slides` to keep
only some slides in a new order (`slides: [3, 1]`). A tag that fails rejects
with a `TemplateRenderError` whose message starts with the slide number:
`slide 2: {{euro(p.preis)}}: Not a function …`.
A slide whose [`flow()`](./text-flow.md) list is longer than its text boxes
is repeated as often as the list needs, up to `limits.flowPages` times
(default 1000).
Jump links between slides of the template go to the first copy of the
slide they point at; a link to a slide the deck leaves out is removed.
For a template from an untrusted source, `untrustedTemplate: true` refuses
one with macros, OLE objects, linked files or program actions; see
[untrusted input](./browser.md#untrusted-input).

The same from the command line:

```bash
npx pptx-templates render templates/Offer.pptx --data data.json -o output/Offer-Ada.pptx
npx pptx-templates render templates/Offer.pptx --data data.json --helpers helpers.js -o out.pptx --slides 3,1
```

Picture paths in the data (`{ "logo": "images/logo.png" }` with
`{{IMAGE logo}}`) are read relative to the folder of the data file;
`--image-root <dir>` sets another folder.

`--helpers` loads a JavaScript module whose exports the tags can call, such
as `module.exports = { euro: (n) => n.toFixed(2) + ' €' }`. It runs as code,
so only pass files you trust. The exit code is `0` when the file was written,
`1` when a tag failed and `2` for an invalid call or an unreadable file.

### Rendering the same template again

On a server, pass the template's path, or read the file once and pass the
same `Buffer` to every `renderDeck` call: that saves opening and parsing it
each time, and passing the `Buffer` saves reading the file too. A file read
into a new `Buffer` for each call counts as a new template.

`renderDeck` then keeps the opened template in memory, up to 16 MiB as a
file and 4 MiB of unpacked XML: for the 16 templates used last (4 MiB of XML
together, usually 1 to 5 MB of memory each). One passed as a `Buffer` is
dropped with the `Buffer`. It also keeps the
compressed XML of the last render (1 MiB of input), which can include
rendered text. The file is read and compared on every call, so a changed
template takes effect at once, and limits and `untrustedTemplate` are checked
every time.

## Listing the commands of a template

`listTemplateCommands` reads a .pptx and returns every tag, slide by slide,
the way `listCommands` does in docx-templates. Use it to check a template, or
to find out which data it expects:

```ts
import { listTemplateCommands } from 'pptx-templates';

const commands = await listTemplateCommands('templates/Offer.pptx');
// [{ slide: 1, shape: 'Title', raw: '{{IF user.vip}}', type: 'IF', code: 'user.vip' }, …]
```

To check a template for mistakes before rendering, use the
[template linter](./template-lint.md).

## Good to know

- PowerPoint often splits text into several runs, even inside a tag (spell
  check, partial edits). Tags are joined across runs, and the inserted value
  takes the formatting of the run where the tag starts.
- An unknown name evaluates to `undefined`, so `{{IF user.vip}}` is simply
  false when `vip` is missing.
- Errors (an unclosed `{{IF}}`, an `END-FOR` without `FOR`, invalid syntax)
  reject `write()` with an error message that names the tag.
- Text inserted from your data is never rendered again, so a value that
  contains `{{` stays literal.
- A tag ends at the first closing delimiter, even inside a string or an
  object literal: `{{'a}}b'}}` and `{{ {a: {b: 1}}.a }}` break, as do
  `${'}'}` with `${`/`}` and `[[ [1, [2]] ]]` with `[[`/`]]`. Pick delimiters
  that don't occur in your expressions. The same applies to text right
  before a tag: in `[[[name]]`, the tag starts at the first `[[`. The
  [linter](./template-lint.md) reports both cases.
- Opening and closing delimiters may differ (`[[`/`]]`, `<%`/`%>`,
  `${`/`}`, `«`/`»`) or be the same (`+++`). Pass the same ones to the
  linter (`--opening-tag`, `--closing-tag`, or `openingTag`/`closingTag` in
  `pptx-templates.json`), or it checks the wrong tags.

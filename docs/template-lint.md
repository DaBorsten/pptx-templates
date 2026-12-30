---
title: Template Linter
description: Find broken template tags, unclosed blocks, unknown variables and AutoCorrect damage before you render.
---

A mistake in a [template](./template-logic.md) usually shows up only when you
render it: an `{{IF}}` without `{{END-IF}}`, a typo in a variable name, or a
quote that PowerPoint's AutoCorrect turned into `’`. `lintTemplate` reads a
.pptx and reports these problems up front, slide by slide and shape by shape.

```ts
import { lintTemplate } from 'pptx-templates';

const { issues, errorCount } = await lintTemplate('templates/Offer.pptx', {
  data: { user: { name: 'Ada', vip: true }, items: [{ name: 'Apples', price: 1.5 }] },
});
// [{ severity: 'warning', rule: 'unknown-property', slide: 2, shape: 'Title',
//    tag: '{{user.nmae}}', range: { start: 7, end: 11 },
//    message: '"nmae" does not exist on "user" (object); did you mean "name"?',
//    part: 'ppt/slides/slide2.xml' }, …]
```

`range` marks the characters of `tag` the issue is about (0-based, `end`
exclusive): the unterminated string, the unexpected character, the unknown
property. Where there is nothing more precise, for an unclosed block, say,
it covers the whole tag.

## Command line

```bash
npx pptx-templates lint deck.pptx
npx pptx-templates lint templates/*.pptx --data example.json
npx pptx-templates lint deck.pptx --schema data.schema.json --max-warnings 0
npx pptx-templates lint deck.pptx --json
```

The output underlines the part of the tag that is wrong:

```text
deck.pptx
  slide 1 › "Textfeld 3"
    error  Unterminated string in template expression "euro(p.preis) + 'Test`"  (syntax)
    tag: {{euro(p.preis) + 'Test`}}
                           ~~~~~~
```

A file can be a pattern: `*` matches any part of a name, `**` any number of
folders. This also works in cmd and PowerShell, which do not expand patterns
themselves. `usage` and `init` take patterns as well.

In a terminal, errors and the underline are red, warnings yellow, and the
rule name and `tag:`/`hint:` labels dimmed. Colors are off when the output is
piped, when `NO_COLOR` is set, or with `--no-color`; `--color` or
`FORCE_COLOR=1` turns them on, for CI logs that render ANSI.

The exit code is `0` without errors, `1` with errors (or more warnings than
`--max-warnings`) and `2` for an invalid call or an unreadable file, so the
command can run in CI. `--opening-tag` and `--closing-tag` set other
delimiters.

### Watch mode

```bash
npx pptx-templates lint deck.pptx --data example.json --watch
```

With `--watch` (or `-w`), the command lints once and then again every time
you save a deck, or the `--data`/`--schema` file. The deck can stay open in
PowerPoint: edit, press Ctrl+S, and the terminal shows the new result. Stop
with Ctrl+C.

- PowerPoint saves into a temporary file and renames it over the deck, which
  fires several file events. The watch waits until they have settled, then
  lints once.
- A file read in the middle of a save (an incomplete ZIP, a JSON file still
  being written) is read again a few times before an error shows. Errors
  never end the watch: fix the file, save, and it lints again.
- Only the named files count. PowerPoint's `~$deck.pptx` owner file and other
  files in the folder are ignored.
- In a terminal, the screen is cleared before each run.
- `--watch` cannot be combined with `--json`.

### Config file

When decks need different data, list them in `pptx-templates.json`. Each
entry pairs a file pattern with the data (or schema) for the decks it
matches:

```text
pptx-templates.json
data/
  cover_de.json    cover_en.json
  report_de.json   report_en.json
customer-a/
  cover_de.pptx    cover_en.pptx
  report_de.pptx   report_en.pptx
customer-b/
  cover_de.pptx    cover_en.pptx
```

```json
{
  "templates": [
    { "files": "{customer}/cover_{lang}.pptx", "data": "data/cover_{lang}.json" },
    { "files": "{customer}/report_{lang}.pptx", "data": "data/report_{lang}.json" }
  ]
}
```

```bash
npx pptx-templates lint            # reads pptx-templates.json in this folder
npx pptx-templates lint --watch
npx pptx-templates lint --config other.json
```

- `files` is a pattern or a list of patterns, relative to the config file.
  `*` matches any part of a name, `**` any number of folders, and
  `{name}` matches like `*` and remembers the part: `data` and `schema`
  fill it in. Above, `customer-a/cover_en.pptx` gets
  `data/cover_en.json`.
- A pattern that matches no file is fine (customer-b has no report);
  the command notes it. If no pattern matches anything, that is an error.
- Data next to the decks works the same:
  `{ "files": "{customer}/deck_{lang}.pptx", "data": "{customer}/data_{lang}.json" }`.
- A deck that two entries match is an error, so the data is never ambiguous.
- Optional top-level `openingTag`, `closingTag` and `fixSmartQuotes` apply to
  all decks; the same options on the command line win.
- With `--watch`, saving any deck, data file or the config file lints again,
  and new decks or folders that match a pattern are picked up.
- Folders starting with `.` and `node_modules` are not searched.

## What it checks

| Rule | Severity | Finds |
|---|---|---|
| `syntax` | error | Tags that cannot be parsed. The hint names the usual cause: quotes or characters replaced by AutoCorrect (`(c)` → `©`, `...` → `…`, `->` → `→`), `=` instead of `==`, `AND` instead of `&&`, a misspelled command (`{{END IF}}`, `{{FOR x items}}`). Also blocked keys like `constructor` or `__proto__`, which `renderTemplate` would only reject while rendering, and a second argument of `flow()` that is no number of entries |
| `unterminated-tag` | error | `{{` without `}}` or the other way round. Often a tag split by a line break (Shift+Enter) or by Enter. Such text stays in the output as it is |
| `unclosed-block` | error | `IF`/`FOR` without `END-IF`/`END-FOR` in the same shape or table |
| `unmatched-tag` | error | `END-IF`, `END-FOR`, `ELSE`, `ELSE-IF` without an opening tag, or an `ELSE` after `ELSE` |
| `unknown-alias` | error | `{{*name}}` without `{{ALIAS name …}}` on the slide |
| `unsupported-location` | error | `IMAGE` in a table cell, `IMAGE` in a placeholder that inherits its position from the layout, `ELSE` that spans table rows, [`flow()`](./text-flow.md) in a table, within a paragraph or over several lists in one text box |
| `unsupported-location` | warning | Tags in slide layouts, masters, speaker notes, charts and SmartArt. `renderTemplate` does not render them, so they stay as they are. `{{HIDE-SLIDE …}}` belongs into the speaker notes (checked there like any expression) and is reported everywhere else |
| `unknown-variable` | warning | A name that is not in `data`/`schema`/`additionalJsContext` and not defined by `FOR`, `EXEC` or an arrow function |
| `unknown-property` | warning | A property path that does not exist, including methods: `user.name.lenght` on a string |
| `not-a-list` | warning | `FOR` over a value that is not a list in the data |

The last three run only with `data` or `schema`. Without them, the linter
cannot know which names your data has. Names inside `FOR` loops are checked
against the first entry of the list.

Markers like `{{each:row}}`, which `modify.setTable` uses to expand nested
tables (`expand: [{ tag: '{{each:row}}', … }]`), are not template tags. The
linter skips them, and `renderTemplate` leaves them in the text for
`setTable`.

## Example data or JSON Schema

`data` is an example of what you pass to `renderTemplate`. A property that is
missing in the example is reported, so the example should contain every
optional property, too. A property that is `null` in the example is not
checked further.

`schema` is a JSON Schema of the data. `$ref` to local definitions, `anyOf`,
`oneOf`, `allOf`, `items`, `prefixItems`, `patternProperties` and
`additionalProperties` are understood. An object with `properties` counts as
closed unless it sets `additionalProperties`: a name that is not listed is
reported, which is what catches typos. An object without `properties`
accepts any name. A name may come from any branch of `anyOf`, `oneOf` and
`allOf`, and from keywords beside a `$ref` (JSON Schema 2019-09 and later).

```ts
import { lintTemplate } from 'pptx-templates';

const result = await lintTemplate('templates/Offer.pptx', {
  schema: {
    type: 'object',
    properties: {
      user: { type: 'object', properties: { name: { type: 'string' } } },
      items: { type: 'array', items: { $ref: '#/$defs/item' } },
    },
    $defs: {
      item: { type: 'object', properties: { name: { type: 'string' }, price: { type: 'number' } } },
    },
  },
  additionalJsContext: { money: (n: number) => `${n.toFixed(2)} €` },
});
```

| Option | Effect |
|---|---|
| `data` | Example data; turns on the name checks |
| `schema` | JSON Schema of the data; can be combined with `data` |
| `additionalJsContext` | Same as in `renderTemplate`: helper names that are not in the data |
| `openingTag`, `closingTag`, `cmdDelimiter` | Other tag delimiters, as in `renderTemplate` |
| `fixSmartQuotes` | Accept typographic quotes, as `renderTemplate` does with the same option. CLI: `--fix-smart-quotes` |

## Quotes from AutoCorrect

Strings in tags need straight quotes (`{{IF name == 'Ada'}}`). PowerPoint
replaces typed quotes with typographic ones (`{{IF name == ’Ada’}}`), which
`renderTemplate` rejects. The linter reports such a tag as a `syntax` error
before you render. Switch the replacement off once in *File › Options ›
Proofing › AutoCorrect Options › AutoFormat As You Type › "Straight quotes"
with "smart quotes"*, then type the quotes in the tag again.

If you render with `fixSmartQuotes: true`, lint with the same option
(`--fix-smart-quotes` on the command line), so the linter accepts the same
tags as the renderer.

## Data usage

`templateDataUsage` answers the opposite question: which fields of the data
do the tags read, and which does no tag read? It shows what a template needs
from the data, and what the data could drop.

```ts
import { templateDataUsage } from 'pptx-templates';

const usage = await templateDataUsage('templates/Offer.pptx', {
  data: { user: { name: 'Ada', mail: 'ada@example.com' }, items: [{ name: 'Apples', price: 1.5 }] },
});
// usage.used:    [{ path: 'user.name', locations: [{ part: 'ppt/slides/slide1.xml', slide: 1, shape: 'Title' }] },
//                 { path: 'items', … }, { path: 'items[].name', … }, { path: 'items[].price', … }]
// usage.unused:  ['user.mail']
// usage.missing: paths the tags read that are not in the data
```

On the command line:

```bash
npx pptx-templates usage templates/Offer.pptx --data example.json
npx pptx-templates usage cover_de.pptx cover_en.pptx --schema data.schema.json
```

```text
templates/Offer.pptx
  used (4)
    user.name      slide 1 › "Title"
    items          slide 2 › "Table"
    items[].name   slide 2 › "Table"
    items[].price  slide 2 › "Table"
  unused (1)
    user.mail
```

With several files, a last section lists the fields that none of them
reads. With a [config file](#config-file), that section comes once per data
file, for the decks that share it (`npx pptx-templates usage` alone reads
`pptx-templates.json`). `--json` prints the result as JSON, and `--watch`
runs again on every save, as with `lint`. Without `--data` or `--schema`,
only the read paths are listed.

How paths are counted:

- **Loops and EXEC are traced back to the data.** In
  `{{FOR p IN items}}{{p.price}}{{END-FOR}}`, `p.price` reads `items[].price`
  (`[]`: every entry). `{{EXEC a = user.address}}{{a.city}}` reads
  `user.address.city`.
- **Output vs. tested.** A value that is output or passed on as a whole
  (`{{user}}`, `{{format(user)}}`, `{{items.map(i => i.name)}}`, `{{user[key]}}`)
  covers every field below it. A value that is only tested (`{{IF user}}`,
  `{{IF items.length > 0}}`) counts itself, not its fields.
- **Unused subtrees are one entry**: `intern` rather than `intern.id`,
  `intern.note`. `items[]` means no field of any entry is read.
- Fields the data shows in only some list entries count for all entries.
- Tags in layouts, masters, notes and charts are not rendered, so they do not
  count. Neither does data your own code reads outside the tags.

## Example data from the tags

`templateDataSkeleton` goes the other way: it builds example data from the
tags. Every path a tag reads gets a placeholder, so a new template can be
linted and rendered before the real data exists. Several decks give one
combined object.

```ts
import { templateDataSkeleton } from 'pptx-templates';

const { data, functions } = await templateDataSkeleton([
  'templates/Offer.pptx',
  'templates/Invoice.pptx',
]);
// data: { user: { name: 'user.name', vip: true },
//         items: [{ name: 'items[].name', price: 1 }] }
// functions: ['money'], called as money(…): pass it as additionalJsContext
```

The placeholders:

| The tags… | Placeholder |
|---|---|
| output the value: `{{user.name}}` | its path as text: `"user.name"` |
| only test it: `{{IF user.vip}}` | `true` |
| call a number method or calculate with it: `{{item.price.toFixed(2)}}`, `{{total * 2}}` | `1` |
| loop over it or call a list method: `{{FOR i IN items}}`, `{{tags.join(', ')}}` | a list with one entry |
| place it as a picture: `{{IMAGE logo}}`, `{{IMAGE ({ data: logo })}}` | `null`, and the path is listed in `images` |

Loops and EXEC names are traced back to the data as in
[data usage](#data-usage). Names that are called (`{{money(total)}}`) are
helpers, not data, and are listed in `functions`; so are methods of an
object (`{{user.format()}}` lists `user.format` and gives `user: {}`). A
value that is only compared (`{{IF total > 100}}`) counts as tested, and
operands of `+` get their path as text. Tags with errors are counted in
`errorCount`.

On the command line:

```bash
npx pptx-templates init templates/Offer.pptx templates/Invoice.pptx    # prints the data
npx pptx-templates init templates/*.pptx -o data/example.json
npx pptx-templates init                                                 # every data file of pptx-templates.json
```

```text
created  data/example.json  2 top-level field(s) from 2 file(s)
```

If the file exists, `init` completes it instead of replacing it: values you
filled in stay (numbers with all their digits), only fields that are missing are added, and list entries
that are objects each get the missing fields. An empty list stays empty.
Run it again after you add tags:

```text
completed  data/example.json  1 field(s) added from 2 file(s)
  + items[].discount
```

A data file that is not valid JSON is never touched. With a
[config file](#config-file), `init` writes each `data` file it names from
the decks mapped to it (entries without `data` are skipped), and creates
missing folders, but only inside the folder of the config file, also where a
link leads. The `{name}` placeholders work as for `lint`: with
`data/cover_{lang}.json`, all `cover_de.pptx` decks of all customers fill
`data/cover_de.json`.

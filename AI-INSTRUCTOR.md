<!-- GENERATED FILE — do not edit AI-INSTRUCTOR.md directly.
     Source: tools/ai-instructor/template.md + the docs/ pages it includes.
     Rebuild: bun run docs:ai (drift is caught by __tests__/ai-instructor.test.ts) -->

# AI Instructor: Generating PowerPoint with pptx-templates

> **For AI assistants (Claude, etc.):** This document teaches you how to write
> correct code with `pptx-templates`. Follow it as authoritative instructions.
>
> **For humans:** Drop this file into your project (or paste it into your AI
> chat / reference it from your CLAUDE.md) and ask your assistant to build
> PowerPoint automation with it. It is generated from the
> [documentation](https://daborsten.github.io/pptx-templates/) — the hand-written
> parts are the mental model, the rules list and the minimal example.

## Mental model (read first)

`pptx-templates` is a **template-based** .pptx engine for **Node.js (server-side
only)**. You never build slides from a blank canvas. Instead you:

1. Design slides in **PowerPoint** and save them as template .pptx files. Give
   every shape you want to automate a **unique, readable name** via PowerPoint's
   Selection pane (`ALT+F10`, rename with `F2`).
2. Load a **root template** (defines masters/theme/size of the output) and any
   number of **source templates**.
3. **Add slides** from source templates to the output, and **modify shapes** on
   them via callbacks (set text, feed chart data, fill tables, swap images).
4. `write()` the result.

Key rule: all `addSlide` / `modifyElement` / `addElement` calls only **queue**
work. Everything executes when you call `await pres.write(...)` (or `.stream()`
/ `.getJSZip()`). Nothing is applied before that.

If the user has no template file yet, tell them to create one in PowerPoint
first — that is the intended workflow. Only generate shapes from scratch via the
PptxGenJS bridge (see below) when there is no reasonable template shape.

## Concepts

Four things explain almost everything about how `pptx-templates` behaves. Read this page before anything else.

### Deferred execution

The single most important thing to know: calls like `addSlide()`, `addElement()`
and `modifyElement()` only **queue** work — including every modification
callback you pass. Nothing is applied to the output presentation until you call
`await pres.write(...)` (or `.stream()` / `.getJSZip()`), which executes the
whole queue in order. Two practical consequences:

- A throwing callback or an unresolvable element selector surfaces as a rejected
  `write()` (with a typed error such as `CallbackError`), not at the line where
  you queued it. Set `continueOnError: true` to log a warning and skip the
  failing modification instead.
- Anything you compute *inside* a callback runs at `write()` time; variables it
  closes over will have their values from that moment, not from when the
  callback was queued.

### The template/root model

Every build starts from a **root template** (`loadRoot`) that the output
presentation is based on, plus any number of further templates (`load`) that
serve as shape and slide sources. This is how it works internally:

- Load a root template to append slides to
- (Probably) load root template again to modify slides
- Load other templates
- Append a loaded slide to (probably truncated) root template
- Modify the recently added slide
- Write root template and appended slides as output presentation

`pptx-templates` is currently limited to _adding_ things to the output
presentation. If you require the ability to, for instance, modify a specific
element on a slide within an existing presentation and leave the rest
untouched, you will need to include all the other slides in the process — see
[looping through the slides of a presentation](https://daborsten.github.io/pptx-templates/slide-management.md#loop-through-the-slides-of-a-presentation).

### 1-based numbering

Slide numbers are **1-based**: `addSlide('shapes', 1)` takes the first slide of
the template labelled `shapes`. The number addresses the slide file inside the
.pptx — it is not necessarily the position in the final deck. Template files
are addressed by filename or the label given to `.load()`.

### One instance, one output

Use **one Automizer instance per presentation build**, and call the output
method (`write`/`stream`/`getJSZip`) **once** per instance. If you need
several output files, create a fresh `new Automizer(...)` per file. Separate
instances are isolated from each other — running several builds concurrently
in the same process (e.g. `Promise.all` in a server) is supported and covered
by a regression test.

## Basic Example

This is a basic example on how to use `pptx-templates` in your code. Before you dive in, make sure you know about [deferred execution](https://daborsten.github.io/pptx-templates/concepts.md) — nothing is applied until `write()` is called. Most of the examples in these docs make use of [these template files](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/pptx-templates).

```ts
import { Automizer } from 'pptx-templates';

// First, let's set some preferences!
const automizer = new Automizer({
  // this is where your template pptx files are coming from:
  templateDir: `my/pptx/templates`,

  // use a fallback directory for e.g. generic templates:
  templateFallbackDir: `my/pptx/fallback-templates`,

  // specify the directory to write your final pptx output files:
  outputDir: `my/pptx/output`,

  // turn this to true if you want to generally use
  // PowerPoint's creationIds instead of slide numbers
  // or shape names:
  useCreationIds: false,

  // Always use the original slideMaster and slideLayout of any
  // imported slide:
  autoImportSlideMasters: true,

  // truncate root presentation and start with zero slides
  removeExistingSlides: true,

  // activate `cleanup` to eventually remove unused files:
  cleanup: false,

  // Set a value from 0-9 to specify the zip-compression level.
  // The lower the number, the faster your output file will be ready.
  // Higher compression levels produce smaller files.
  compression: 0,

  // Please note: An image that is imported more than once (e.g. a logo on
  // several slides) is stored only once in the output file. There is no
  // setting for that, identical media files are always shared.

  // You can enable 'archiveType' and set mode: 'fs'.
  // This will extract all templates and output to disk.
  // It will not improve performance, but it can help debugging:
  // You don't have to manually extract pptx contents, which can
  // be annoying if you need to look inside your files.
  // archiveType: {
  //   mode: 'fs',
  //   baseDir: `${__dirname}/../__tests__/pptx-cache`,
  //   workDir: 'tmpWorkDir',
  //   cleanupWorkDir: true,
  // },

  // use a callback function to track pptx generation process.
  // statusTracker: myStatusTracker,

  // Console log verbosity: 0 shows errors only, 1 adds warnings (default),
  // 2 adds info & debug output. You can also inject a custom logger
  // implementing ILogger (or NullLogger for complete silence):
  // logger: new NullLogger(),
  verbosity: 1,

  // By default, a throwing modification callback or an unresolvable
  // element selector rejects write() with a typed error (CallbackError,
  // ElementNotFoundError). Set to true to log a warning and skip the
  // failing modification instead:
  // continueOnError: false,

  // Remove all unused placeholders to prevent unwanted overlays:
  cleanupPlaceholders: false,

  // Use a customized version of PptxGenJS if required:
  // pptxGenJs: PptxGenJS,
});

// Now we can start and load a pptx template.
// With removeExistingSlides set to 'false', each addSlide will append to
// any existing slide in RootTemplate.pptx. Otherwise, we are going to start
// with a truncated root template.
let pres = automizer
  .loadRoot('RootTemplate.pptx')
  // We want to make some more files available and give them a handy label.
  .load('SlideWithShapes.pptx', 'shapes')
  .load('SlideWithGraph.pptx', 'graph')
  // Skipping the second argument will not set a label.
  .load('SlideWithImages.pptx');

// Get useful information about loaded templates:
/*
const presInfo = await pres.getInfo();
// The visible slides of a template, in presentation order. Slides that were
// removed from the presentation (e.g. by 'removeExistingSlides') are skipped,
// even if their slide file is still contained in the .pptx.
const mySlides = presInfo.slidesByTemplate('shapes');
// 'slide.number' is the number of the slide file inside the .pptx and can be
// passed to addSlide(); it is not necessarily the position in the deck.
const mySlide = presInfo.slideByNumber('shapes', 2);
const myShape = presInfo.elementByName('shapes', 2, 'Cloud');
*/

// addSlide takes two arguments: The first will specify the source
// presentation's label to get the template from, the second will set the
// slide number to require.
pres
  .addSlide('graph', 1)
  .addSlide('shapes', 1)
  .addSlide('SlideWithImages.pptx', 2);

// Finally, we want to write the output file.
pres.write('myPresentation.pptx').then((summary) => {
  console.log(summary);
});
```

Templates don't have to come from disk: `load` and `loadRoot` also accept a
`Buffer` (e.g. from a database or an upload). A name is required for buffered
templates:

```ts
declare const rootBuffer: Buffer;
declare const contentBuffer: Buffer;

const pres = automizer
  .loadRoot(rootBuffer)
  .load(contentBuffer, 'content');
```

See [Output](https://daborsten.github.io/pptx-templates/output.md) for the other output formats — a `ReadableStream` or the underlying JSZip instance.

## Selecting slides and shapes

`pptx-templates` needs a selector to find the required shape on a template slide. While an imported .pptx file is identified by filename or custom label, there are different ways to address its slides and shapes.

### Select slide by number and shape by name

If your .pptx-templates are more or less static and you do not expect them to evolve a lot, it's ok to use the slide number and the shape name to find the proper source of automation.

```ts
// This will take slide #2 from 'SlideWithGraph.pptx' and expect it
// to contain a shape called 'ColumnChart':
pres.addSlide('SlideWithGraph.pptx', 2, (slide) => {
  // `slide` is slide #2 of 'SlideWithGraph.pptx'
  slide.modifyElement('ColumnChart', [
    /* ... */
  ]);
});

// This example will take slide #1 from 'RootTemplate.pptx' and place
// 'ColumnChart' from slide #2 of 'SlideWithGraph.pptx' on it.
pres.addSlide('RootTemplate.pptx', 1, (slide) => {
  // `slide` is slide #1 of 'RootTemplate.pptx'
  slide.addElement('SlideWithGraph.pptx', 2, 'ColumnChart', [
    /* ... */
  ]);
});

// In case you have two or more shapes on your template slide with the same name,
// you can address the target by nameIdx:
pres.addSlide('SlideWithGraph.pptx', 1, (slide) => {
  // Starting from 0, this will find the second shape named 'ColumnChart'
  // on the slide.
  slide.modifyElement(
    {
      name: 'ColumnChart',
      nameIdx: 1,
    },
    [
      /* ... */
    ],
  );
});
```

> You can display and manage shape names directly in PowerPoint by opening the "Selection"-pane for your current slide. Hit `ALT+F10` and PowerPoint will give you a (nested) list including all (grouped) shapes. You can edit a shape name by double-click or by hitting `F2` after selecting a shape from the list. [See MS-docs for more info.](https://support.microsoft.com/en-us/office/use-the-selection-pane-to-manage-objects-in-documents-a6b2fd3e-d769-46c1-9b9c-b94e04a72550)

But be aware: Whenever your template slides are rearranged or a template shape is renamed, you need to update your code as well.

Please also make sure that each shape to add or modify has a unique name on its slide. Otherwise, only the last matching shape will be taken as target.

### Select slides by creationId

Additionally, each slide and shape is stored together with a (more or less) unique `creationId`. In XML, it looks like this:

```xml
<p:cNvPr name="MyPicture" id="64">
    <a:extLst>
        <a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">
            <a16:creationId id="{0980FF19-E7E7-493C-8D3E-15B2100EA940}" xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main"/>
        </a:ext>
    </a:extLst>
</p:cNvPr>
```

This is where `name` and `creationId` are coupled together for each shape.

While our shape could now be identified by both, `MyPicture` or by `{0980FF19-E7E7-493C-8D3E-15B2100EA940}`, `creationIds` for slides consist of an integer value, e.g. `501735012` below:

```xml
<p:extLst>
   <p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}">
      <p14:creationId val="501735012" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"/>
   </p:ext>
</p:extLst>
```

You can add a simple code snippet to get a list of the available `creationIds` of your loaded templates:

```ts
const pres = automizer
  .loadRoot(`RootTemplate.pptx`)
  .load(`SlideWithShapes.pptx`, 'shapes');

const creationIds = await pres.setCreationIds();

// This is going to print the slide creationId and a list of all
// shapes from slide #1 in `SlideWithShapes.pptx` (aka `shapes`).
console.log(
  creationIds
    .find((template) => template.name === 'shapes')
    .slides.find((slide) => slide.number === 1),
);
// Find the corresponding slide-creationId and -number on top of this list.
```

If your templates are not final and if you expect to have new slides and shapes added in the future, it is worth the effort and use `creationId` in general:

```ts
const automizer = new Automizer({
  templateDir: `${__dirname}/pptx-templates`,
  outputDir: `${__dirname}/pptx-output`,
  // turn this to true and use creationIds for both, slides and shapes
  useCreationIds: true,
});
```

Regarding shapes, it is also possible to use a `creationId` and the shape name as a fallback. These are the different types of a `FindElementSelector`:

```ts
import { FindElementSelector } from 'pptx-templates';

// This is default when set up with `useCreationIds: true`:
const myShapeSelectorCreationId: FindElementSelector =
  '{E43D12C3-AD5A-4317-BC00-FDED287C0BE8}';

// pptx-generator will try to find the shape even if one of the given keys
// won't match any shape on the target slide:
const myShapeSelectorFallback: FindElementSelector = {
  creationId: '{E43D12C3-AD5A-4317-BC00-FDED287C0BE8}',
  name: 'Drum',
};

// Use this only if `useCreationIds: false`:
const myShapeSelectorName: FindElementSelector = 'Drum';

// Whenever `useCreationIds` was set to true, you need to replace slide numbers
// by `creationId`, too:
await pres.addSlide('shapes', 4167997312, (slide) => {
  // slide is now #1 of `SlideWithShapes.pptx`
  slide.addElement('shapes', 273148976, {
    creationId: '{E43D12C3-AD5A-4317-BC00-FDED287C0BE8}',
    name: 'Drum',
  });
  // 'Drum' is from #2 of `SlideWithShapes.pptx`, see __tests__ dir for an
  // example.
});
```

If you decide to use the `creationId` method, you are safe to add, remove and rearrange slides in your templates. It is also no problem to update shape names, and you also don't need to pay attention to unique shape names per slide.

> Please note: PowerPoint is going to update a shape's `creationId` only in case the shape was copied & pasted on a slide with an already existing identical shape `creationId`. If you were copying a slide, each shape `creationId` will be copied, too. As a result, you have unique shape ids, but different slide `creationIds`. If you are now going to paste a shape an such a slide, a new creationId will be given to the pasted shape. As a result, slide ids are unique throughout a presentation, but shape ids are unique only on one slide.

### Find and Modify Shapes

There are basically two ways to access a target shape on a slide:

- `slide.modifyElement(...)` requires an existing shape on the current slide,
- `slide.addElement(...)` adds a shape from another slide to the current slide.

Modifications can be applied to both in the same way:

```ts
import { modify, CmToDxa } from 'pptx-templates';

pres.addSlide('shapes', 2, (slide) => {
  // This will only work if there is a shape called 'Drum'
  // on slide #2 of the template labelled 'shapes'.
  slide.modifyElement('Drum', [
    // You can use some of the builtin modifiers to edit a shape's xml:
    modify.setPosition({
      // set position from the left to 5 cm
      x: CmToDxa(5),
      // or use a number in DXA unit
      h: 5000000,
      w: 5000000,
    }),
    // Log your target xml into the console:
    modify.dump,
  ]);
});

pres.addSlide('shapes', 1, (slide) => {
  // This will import the 'Drum' shape from
  // slide #2 of the template labelled 'shapes'.
  slide.addElement('shapes', 2, 'Drum', [
    // add modifiers as seen in the example above
  ]);
});
```

### Inspect a slide from inside the callback

Besides `pres.getInfo()` (see the [Basic Example](https://daborsten.github.io/pptx-templates/getting-started.md#basic-example)),
an added slide can describe itself at `write()` time. Prefer inspecting over
guessing shape names — an unresolvable selector rejects `write()` (or is
skipped with `continueOnError: true`), so listing what is actually there beats
retrying name variations:

```ts
pres.addSlide('myTemplate.pptx', 1, async (slide) => {
  // All shapes on this slide, with name, id, position and type:
  const elements = await slide.getAllElements();
  // Only certain tags, e.g. text-bearing shapes:
  const shapes = await slide.getAllElements(['sp']);
  // The slide's dimensions:
  const dimensions = await slide.getDimensions();
});
```

### Find all text elements on a slide

When processing an added slide, you might want to apply a modifier to any existing text element. Call `slide.getAllTextElementIds()` for this:

```ts
import { Automizer, modify } from 'pptx-templates';

pres.addSlide('myTemplate.pptx', 1, async (slide) => {
  const elements = await slide.getAllTextElementIds();
  elements.forEach((element) => {
    // element has a text body:
    slide.modifyElement(element, [modify.setText('my text')]);
    // ... or use the tag replace function:
    slide.modifyElement(element, [
      modify.replaceText([
        {
          replace: 'TAG',
          by: {
            text: 'my tag text',
          },
        },
      ]),
    ]);
  });
});
```

## Modify Text

You can select and import generic shapes from any loaded template. It is possible to update the containing text in several ways:

```ts
import { ModifyTextHelper, XmlElement } from 'pptx-templates';

pres.addSlide('SlideWithImages.pptx', 1, (slide) => {
  // You can directly modify the child nodes of <p:sp>
  slide.addElement('shapes', 2, 'Arrow', (element: XmlElement) => {
    element.getElementsByTagName('a:t').item(0).textContent = 'Custom content';
  });

  // You might prefer a built-in function to set text:
  slide.addElement('shapes', 2, 'Arrow', [
    ModifyTextHelper.setText('This is my text'),
  ]);
});
```

### Replace tagged text

`pptx-templates` also provides a powerful helper to replace tagged text. You can use e.g. `{{myTag}}` on your slide and apply a modifier to insert dynamic text. Font style can be inherited from template or updated by the modifier.

```ts
import { modify } from 'pptx-templates';

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  slide.modifyElement(
    // This is the name of the target element on slide #1 of
    // 'TextReplace.pptx
    'replaceText',
    // This will look for a string `{{replace}}` inside the text
    // contents of 'replaceText' shape
    modify.replaceText([
      {
        replace: 'replace',
        by: {
          text: 'Apples',
        },
      },
    ]),
  );
});
```

### MultiText: styled paragraphs and lists

You can use `modify.setMultiText` to replace all text contents of an existing textfield by styled paragraphs, bulleted lists and text runs:

```ts
import { modify } from 'pptx-templates';

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  slide.modifyElement(
    'setText',
    modify.setMultiText([
      {
        paragraph: {
          bullet: true,
          level: 0,
          marginLeft: 41338,
          indent: -87325,
          alignment: 'l',
        },
        textRuns: [
          {
            text: 'Bullet point level 0',
            style: {
              isItalics: true,
              color: {
                type: 'srgbClr',
                value: 'CCCCCC',
              },
            },
          },
        ],
      },
    ]),
  );
});
```

Within a text run, `\n` and `\v` (U+000B, the character PowerPoint itself uses for
a soft line break created with Shift+Enter) are converted into an `<a:br/>` line
break inside the same paragraph. Add another entry to the array if you need a real
paragraph with its own bullet, level and alignment.

`paragraph.lineSpacing`, `spaceBefore` and `spaceAfter` take points as a plain
number, or `{ percent: 100 }` for spacing relative to the line height (100 =
one line) — the relative form scales with the paragraph's font size.

### Convert HTML to text contents

It is also possible to directly convert an HTML page into pptx text contents. HTML code will be flattened and converted into a MultiText array.

```ts
import { modify } from 'pptx-templates';

const html =
  '<html><body>' +
  '<h2 style="text-align: center">Quarterly report</h2>' +
  '<p>Plain text with <strong>bold</strong>, <em>italics</em> and ' +
  '<span style="color: #ff0000; font-size: 12pt">styling</span>.</p>' +
  '<ul>' +
  '<li>bullet level 0' +
  '<ul><li>bullet level 1</li></ul>' +
  '</li>' +
  '</ul>' +
  '<ol><li>numbered</li><li>list</li></ol>' +
  '<p><a href="https://example.com">external link</a> and ' +
  '<a href="3">a link to slide 3</a></p>' +
  '</body></html>';

pres.addSlide('TextReplace.pptx', 1, (slide) => {
  slide.modifyElement('setText', modify.htmlToMultiText(html));
});
```

#### What HTML is supported

PPTX text is strictly flat: a text body is a list of paragraphs, each a list of
text runs, with no nesting anywhere. HTML hierarchy is therefore *projected*
onto that — nested inline tags become one run with accumulated character
properties, nested lists become paragraphs with a 0-based level, and a block
inside a block (`<li><p>…</p></li>`) yields a single paragraph, with the
innermost block winning.

| | Supported |
|---|---|
| Paragraphs | `<p>`, `<div>`, `<h1>`–`<h6>`, `<blockquote>`, `<pre>`, `<section>` & friends |
| Lists | `<ul>`, `<ol>`, `<li>`, nested to 9 levels. `<ol>` renders as real automatic numbering (1. / a. / i. per level) |
| Inline | `<strong>`/`<b>`, `<em>`/`<i>`, `<u>`/`<ins>`, `<s>`/`<strike>`/`<del>`, `<sub>`, `<sup>`, `<code>`/`<kbd>`/`<samp>` (monospace), `<mark>`, `<br>`, `<span>`, `<a>`, `<font>` |
| Links | `<a href="https://…">` external, `<a href="3">` to slide 3 |
| CSS (on any element) | `font-size` (`px` converted at 96dpi, or `pt`), `color`, `background-color` (highlight), `font-weight`, `font-style`, `text-decoration`, `font-family`, `text-align` |

Both list-nesting styles work and produce identical output — properly nested
(`<li>text<ul>…</ul></li>`) and the sibling form CKEditor emits
(`<ul><li/><ul>…</ul></ul>`).

Good to know:

- The input has to be wrapped in `<html><body>…</body></html>`, and is parsed as
  XML: quote your attributes and close your container tags, as WYSIWYG editors
  do. `&nbsp;`, `&amp;` and an unclosed `<br>` are fine.
- The content of `<style>`, `<script>`, `<head>` and `<title>` is skipped. HTML
  without any text leaves one empty paragraph.
- Colors can be written in any CSS notation (`#f00`, `red`, `rgb(255,0,0)`) and
  are normalized to the 6-digit hex OOXML requires.
- Relative font sizes (`em`, `%`) are ignored rather than guessed, leaving the
  size inherited from the template.
- Whitespace collapses the way a browser collapses it; `&nbsp;` survives.
- Vertical spacing mirrors the browser's default stylesheet: `<p>`, headings
  and the outer edges of lists get one collapsed gap of one line height
  (`spaceBefore: { percent: 100 }`, so it scales with each paragraph's font
  size), while items of the same list sit tight. A trailing `<br>` before a
  closing block tag is dropped, exactly as a browser renders it; a deliberate
  `<br><br>` keeps its one empty line.
- Alignment is only written when the HTML asks for it — otherwise the target
  shape's layout keeps deciding.
- Font size and color of the target shape's existing text are used as the
  fallback style, so generated text keeps the template's look.
- `<table>` markup has no equivalent in a single text shape: the cell text is
  kept, but flattened into one paragraph. Use `modify.setTableData` for
  [tables](https://daborsten.github.io/pptx-templates/tables.md).
- `<a href="4">` is a slide **number in the finished output deck**, counting the
  root template's existing slides — not the index of your `addSlide()` calls.
  The target slide has to exist, or the relationship dangles and PowerPoint
  shows the text underlined but unlinked, without a warning.
- A `color` on an `<a>` element is written to the run, but PowerPoint paints
  hyperlink text in the theme's `<a:hlink>` color regardless. To restyle links,
  change that theme color; per-link colors are not achievable in PPTX.

### Text helpers (MultiText/HTML)

Generate complex text (multiple runs, links, bullets) either from a structured value or directly from HTML.

```ts
// From structured paragraphs
slide.modifyElement('TextBox', [
  ModifyTextHelper.setMultiText([
    {
      paragraph: { bullet: false },
      textRuns: [
        { text: 'Hello ', style: { isBold: true } },
        { text: 'World' },
      ],
    },
  ]),
]);

// From HTML - note the required <html><body> wrapper
const html =
  '<html><body><p><b>Bold</b> and ' +
  '<a href="https://example.com">link</a></p></body></html>';
slide.modifyElement('TextBox', [ModifyTextHelper.htmlToMultiText(html)]);
```

`HtmlToMultiTextHelper` and `MultiTextHelper` also support hyperlinks: an
external target (`<a href="https://...">`) or a slide number for an internal
link (`<a href="3">`). See [What HTML is supported](#what-html-is-supported)
above for the full tag and CSS coverage, and the tests:

- [Replace text by MultiText objects](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/replace-multi-text.test.ts)
- [Replace text by HTML](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/replace-multi-text-html.test.ts)
- [HTML conversion rules, unit level](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/html-to-multitext-converter.test.ts)

### Find out more

- [Replace and style by tags](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/replace-tagged-text.test.ts)
- [Modify text elements using getAllTextElementIds](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/get-all-text-element-ids.test.ts)
- [Replace text by multitext objects](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/replace-multi-text.test.ts)
- [Soft line breaks inside a text run](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/replace-multi-text-linebreaks.test.ts)
- [Replace text by HTML](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/replace-multi-text-html.test.ts)

## Template Logic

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

### Commands

| Tag | Effect |
|---|---|
| `{{expr}}`, `{{= expr}}`, `{{INS expr}}` | Insert the value. `null`/`undefined` insert nothing, arrays are joined with `, `, and `\n` becomes a line break |
| `{{IF expr}}` … `{{ELSE-IF expr}}` … `{{ELSE}}` … `{{END-IF}}` | Keep the first branch whose condition is truthy |
| `{{FOR item IN expr}}` … `{{END-FOR}}` | Repeat the content for each entry. Inside the loop, `item` and `$item` are the entry and `$idx` is the 0-based index |
| `{{EXEC name = expr; other = expr}}`, `{{! …}}` | Set variables for the rest of the slide. Nothing is inserted |
| `{{ALIAS name command}}` … `{{*name}}` | Define a shorthand for a command, e.g. `{{ALIAS fullName INS user.first + ' ' + user.last}}` |
| `{{HTML expr}}` | Insert HTML as formatted paragraphs (bold, italic, lists, links, …) through the [HTML converter](https://daborsten.github.io/pptx-templates/text.md) |
| `{{LINK expr}}` | Insert a hyperlink. `expr` is a URL or `({ url, label })`. A number as `url` links to that slide of the output |
| `{{IMAGE expr}}` | Place a picture where the shape is (see [Images](#images)). Needs `slide.modify` |
| `{{HIDE-SLIDE expr}}` | In the speaker notes: `renderDeck` leaves the slide out when `expr` is true (see [Hide Slides](https://daborsten.github.io/pptx-templates/hide-slide.md)). Anywhere else it is removed and does nothing |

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

### Tables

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

### Images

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
| `shape` | Shape the picture is cropped to: any DrawingML preset, e.g. `'ellipse'`, `'heart'`, `'star5'` (see [Shape Geometry](https://daborsten.github.io/pptx-templates/shape-geometry.md)). Default `'rect'`, or `'roundRect'` with `cornerRadius` |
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

#### Picture placeholders: the tag in the alt text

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

##### Conditions and loops in the alt text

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

In a [`flow()` card](https://daborsten.github.io/pptx-templates/text-flow.md#cards-one-entry-in-several-text-boxes)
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

### Expressions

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

#### Templates you did not write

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
quotes"*. The [template linter](https://daborsten.github.io/pptx-templates/template-lint.md) finds tags that already
contain typographic quotes.

As in docx-templates, the `fixSmartQuotes` option replaces typographic
quotes with straight ones before a command is parsed (`“ ” „` → `"`,
`‘ ’ ‚` → `'`). The replacement covers the whole command, including quotes
inside a string: `{{'Ada’s'}}` then becomes `'Ada's'` and fails. Guillemets
(`»Ada«`) are not replaced.

Wrap an object literal in parentheses: `{{LINK ({ url: x })}}`. Without them,
the `}}` of the object closes the tag.

### Async data

`data` can be a Promise, and functions in `data` can return Promises. The
result of every tag is awaited, so `{{FOR p IN loadProjects()}}` works. To use
properties of an async result, store it first:
`{{EXEC user = loadUser()}}{{user.name}}`.

### Options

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
| `limits` | see [untrusted input](https://daborsten.github.io/pptx-templates/browser.md#untrusted-input) | How large a template may be and how much its expressions may compute for a deck; raise a limit or set it to `Infinity` for trusted templates |
| `allowedLinkSchemes` | | Schemes `{{LINK}}` and `<a href>` in `{{HTML}}` may use besides `http`, `https`, `mailto` and `tel`, e.g. `['file']`. See [allowed link schemes](https://daborsten.github.io/pptx-templates/hyperlinks.md#allowed-link-schemes) |
| `rejectNullish` | `false` | Throw when an insertion is `null` or `undefined` |
| `errorHandler(error, command)` | | Called when a command fails. Its return value is used instead (inserted text, HTML, condition, list, …). For `LINK`, a value that is no valid link is inserted as text; a picture that fails is left out |
| `failFast` | `true` | `false`: keep going and throw one error listing all failed commands at the end |
| `processLineBreaks` | `true` | Turn `\n` in inserted values into line breaks |
| `fixSmartQuotes` | `false` | Replace typographic quotes (`“ ” „ ‘ ’ ‚`) with straight ones before parsing, as in docx-templates |
| `imageRoot` | | Folder that file paths in `{{IMAGE}}` values are read from (`"images/logo.png"`). Paths cannot leave it |
| `fonts` | | Font files or folders that [`flow()`](https://daborsten.github.io/pptx-templates/text-flow.md) measures text with, searched before the system fonts |
| `flowOverflow` | `'warn'` | `'error'`: throw when entries of [`flow()`](https://daborsten.github.io/pptx-templates/text-flow.md) fit into none of its text boxes |
| `flowPage` | `0` | Which of the slides a [`flow()`](https://daborsten.github.io/pptx-templates/text-flow.md) list needs to render (0-based); see `countFlowPages` |
| `onFlowPages` | | Called with the number of slides the `flow()` lists of a slide need |

### Rendering a whole deck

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
A slide whose [`flow()`](https://daborsten.github.io/pptx-templates/text-flow.md) list is longer than its text boxes
is repeated as often as the list needs, up to `limits.flowPages` times
(default 1000).
Jump links between slides of the template go to the first copy of the
slide they point at; a link to a slide the deck leaves out is removed.
For a template from an untrusted source, `untrustedTemplate: true` refuses
one with macros, OLE objects, linked files or program actions; see
[untrusted input](https://daborsten.github.io/pptx-templates/browser.md#untrusted-input).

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

#### Rendering the same template again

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

### Listing the commands of a template

`listTemplateCommands` reads a .pptx and returns every tag, slide by slide,
the way `listCommands` does in docx-templates. Use it to check a template, or
to find out which data it expects:

```ts
import { listTemplateCommands } from 'pptx-templates';

const commands = await listTemplateCommands('templates/Offer.pptx');
// [{ slide: 1, shape: 'Title', raw: '{{IF user.vip}}', type: 'IF', code: 'user.vip' }, …]
```

To check a template for mistakes before rendering, use the
[template linter](https://daborsten.github.io/pptx-templates/template-lint.md).

### Good to know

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
  [linter](https://daborsten.github.io/pptx-templates/template-lint.md) reports both cases.
- Opening and closing delimiters may differ (`[[`/`]]`, `<%`/`%>`,
  `${`/`}`, `«`/`»`) or be the same (`+++`). Pass the same ones to the
  linter (`--opening-tag`, `--closing-tag`, or `openingTag`/`closingTag` in
  `pptx-templates.json`), or it checks the wrong tags.

## Text Flow

A list that is too long for one text box often has to continue in a second
and a third one, like the columns of a newspaper. Write the same loop into
every text box and wrap the list in `flow()`:

```text
{{FOR item IN flow(items)}}
{{item.title}}
{{item.text}}
{{END-FOR}}
```

```ts
import { modify } from 'pptx-templates';

const items = [{ title: 'Apples', text: 'Grown in the valley …' }];

pres.addSlide('Columns.pptx', 1, (slide) => {
  slide.modify(modify.renderTemplate({ items }));
});
```

`flow()` fills the text boxes in reading order: the leftmost box first, and
of boxes that sit on top of each other the upper one first. An entry is never
split: it goes into the first box that still has room for all of its
paragraphs. Boxes that are not needed stay empty.

Nothing has to be configured. How much fits into a box comes from the slide
itself: the size of the box and its margins, the font, size and weight of
each run, line spacing, space before and after paragraphs, indents and
bullets, including what the shape inherits from its layout, master and
theme. The boxes may be formatted differently and have different widths.

### A fixed number of entries per box

A second argument limits how many entries a box takes, for example one card
per box:

```text
{{FOR item IN flow(items, 1)}}
{{item.title}}
{{item.text}}
{{END-FOR}}
```

The height still counts: an entry that does not fit moves on to the next box.
The number can differ from box to box (`flow(items, 2)` in the first one,
`flow(items, 1)` in the others) and can come from the data
(`flow(items, perBox)`). With three such boxes and seven entries,
`renderDeck` makes three slides: 1 2 3, 4 5 6, 7.

### Cards: one entry in several text boxes

Sometimes an entry fills more than one text box, such as a column with a
project on a CV page: one box for the customer, one for the content with
bullets, one for the period, each with a size of its own. Select the shapes
of each column in PowerPoint, background and lines included, and group them
(Ctrl+G). Then write the loop into every text box of the group:

```text
{{FOR p IN flow(projects, 1)}}
Customer: {{p.customer}}
{{END-FOR}}
```

```text
Content:
{{FOR p IN flow(projects, 1)}}
{{p.content}}
{{END-FOR}}
```

The flow boxes of one list inside one group form a card, and all boxes of a
card show the same entries. An entry goes into a card only if its part fits
into every box of the card; otherwise it goes on to the next card. The cards
are filled in reading order like single boxes, and `renderDeck` continues on
a copy of the slide when they are full. With three cards and seven projects,
that makes three slides: 1 2 3, 4 5 6, 7.

A card that stays empty, such as the last two columns of the last slide, is
removed with everything in its group. A box that is not in a group is a card
of its own, as before. Without `, 1`, a card takes as many entries as fit
into all of its boxes.

### Counting instead of measuring

When every box or card takes a fixed number of entries anyway, the
measuring can be switched off with a third argument:

```text
{{FOR p IN flow(projects, 1, { measure: false })}}
Customer: {{p.customer}}
{{END-FOR}}
```

Then `flow()` only counts: one project per card, and once all cards of the
slide are filled, the rest continues on copies of the slide. Fonts and box
heights play no part. A text that is too long stays in its box and runs
over its edge in PowerPoint, instead of moving to the next card. The number
of entries per box is required with `{ measure: false }`.

### How it measures

While the boxes are filled, each entry is rendered into a copy of the box it
is tried in. Its paragraphs are broken into lines with the advance widths from the
font file, the way PowerPoint sets text: at spaces and after hyphens, a word
longer than the line by characters, and a line height of 1.2 × the font size
(× the line spacing). Text around the loop, such as a heading above it,
counts as well, on each slide the way it is shown there: a line inside
`{{IF flowPage == 1}}` takes room on the first slide only. So does a line that
depends on the place of an entry in its box, such as a separator inside
`{{IF $idx > 0}}`. The copies are thrown away; `EXEC` assignments of these trial
renders are undone, so a counter in the loop counts every entry once.
An entry that renders nothing, because an `{{IF}}` in the loop leaves it out,
takes no room. A box in a group that was resized is measured at the size it
is shown at.
Boxes that are the same apart from their position and name, such as three
equal columns, share one measurement. Each box is measured by itself when
the loop contains an `HTML` tag or an `errorHandler` is set, since those
trial renders have effects beyond their text.
Functions in the data run during these trial renders as well, how often
depends on the boxes and is not fixed, so they should not count or change
anything outside the template: a counter belongs in `EXEC`.

Measuring a slide with 24 entries in three boxes takes about 0.04 seconds.

### Fonts

The fonts are read from the system font folders (Windows, macOS, Linux).
Where a font is not installed, a font with the same metrics is used: Liberation
Sans or Arimo for Arial, Liberation Serif or Tinos for Times New Roman,
Liberation Mono or Cousine for Courier New, Carlito for Calibri, Caladea for
Cambria. On a Linux server without the Microsoft fonts, install these (Debian
and Ubuntu: `fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea`).

Fonts that are in neither place can be given as files or folders:

```ts
import { modify } from 'pptx-templates';

const items = [{ title: 'Apples', text: 'Grown in the valley …' }];

pres.addSlide('Columns.pptx', 1, (slide) => {
  slide.modify(
    modify.renderTemplate({ items }, { fonts: ['assets/fonts'] }),
  );
});
```

Or as bytes, with a name for messages, for example from a database or in the
[browser](https://daborsten.github.io/pptx-templates/browser.md#fonts-for-flow):

```ts
import fs from 'fs';
import { modify } from 'pptx-templates';

const fonts = [
  { name: 'Carlito.ttf', data: fs.readFileSync('assets/fonts/Carlito.ttf') },
];

pres.addSlide('Columns.pptx', 1, (slide) => {
  slide.modify(
    modify.renderTemplate({ items: [] }, { fonts, systemFonts: false }),
  );
});
```

`systemFonts: false` measures with the `fonts` only, without the system font
folders: the result is then the same on every machine, and in the browser
(where it is the default). A preview in the browser matches the server's deck
only this way.

If a font cannot be found at all, `flow()` logs a warning and measures with
Liberation Sans, Arial or another sans-serif font it finds instead.

### Lists longer than one slide

When the boxes are full, the list continues on a copy of the slide: the same
boxes, filled with the next entries. `renderDeck` (and
`pptx-templates render`) adds these copies by itself, right after the slide:

```ts
import fs from 'fs';
import { renderDeck } from 'pptx-templates';

const items = [{ title: 'Apples', text: 'Grown in the valley …' }];

fs.writeFileSync('output/Columns.pptx', await renderDeck('templates/Columns.pptx', { items }));
```

Everything else on the slide repeats as well. `flowPage` (1, 2, …) and
`flowPages` tell the copies apart:

```text
Products {{IF flowPage > 1}}(continued){{END-IF}}
Page {{flowPage}} of {{flowPages}}
```

With `addSlide`, the deck is planned before anything is rendered, so ask
first how many slides the list needs and add them yourself. `flowPage` (0-based)
picks the part of the list each one shows:

```ts
import { countFlowPages, FlowCache, modify } from 'pptx-templates';

const items = [{ title: 'Apples', text: 'Grown in the valley …' }];
const data = { items };

const flowCache = new FlowCache();
const pages = await countFlowPages('templates/Columns.pptx', 1, data, {
  flowCache,
});
for (let page = 0; page < pages; page++) {
  pres.addSlide('Columns.pptx', 1, (slide) => {
    slide.modify(modify.renderTemplate(data, { flowPage: page, flowCache }));
  });
}
```

The `flowCache` is optional. Measuring a long list takes time, and with the
cache the copies of the slide share one measurement instead of each
measuring the whole list again. Use a `new FlowCache()` per template slide
and set of data. `renderDeck` does this by itself.

`flowRest(list)` returns the entries that neither this slide nor one before
it shows (one that is too large for every box is always among them), for
example for a note at the bottom:

```text
{{IF flowRest(items).length}}{{flowRest(items).length}} more on the next slide{{END-IF}}
```

Rendered without `flowPage` (a single `addSlide`), the entries that need
another slide are left out and a warning is logged. An entry too large for
every box is left out as well, also by `renderDeck`; the entries after it
are placed as usual, and the warning names it. `flowOverflow: 'error'` turns
these warnings into errors:

```ts
import { modify } from 'pptx-templates';

const items = [{ title: 'Apples', text: 'Grown in the valley …' }];

pres.addSlide('Columns.pptx', 1, (slide) => {
  slide.modify(
    modify.renderTemplate({ items }, { flowOverflow: 'error' }),
  );
});
```

### Continuing on another slide

`flowContinue(list)` is `list` without the entries that `flow()` shows on
the slides before it in the output of `renderDeck`. A first slide can show
as many projects as fit into one text box, and a second slide the rest, one
per column:

```text
{{FOR p IN flow(projects)}}
{{p.name}}
{{END-FOR}}
```

```text
{{FOR p IN flow(flowContinue(projects), 1)}}
{{p.name}}
{{END-FOR}}
```

Without more, the first slide would repeat until every project is on it.
`{{HIDE-SLIDE flowPage > 1}}` in its speaker notes keeps only its first
copy (see [Hide Slides](https://daborsten.github.io/pptx-templates/hide-slide.md)); entries of hidden copies count
as not shown. The second slide repeats as usual while projects are left.

- Objects are compared with `===`: the objects of your data count as shown
  wherever `flow()` showed them. Strings and numbers count only for the
  same list, `projects` itself or a `flowContinue(projects)`; of equal ones,
  as many are skipped as were shown. A list built anew in the template
  (`projects.map(…)`, `filter(…)`) is a different list.
- With the `flowPage` option, each slide shows that part of its lists, and
  `flowContinue()` goes on after it.
- `{{HIDE-SLIDE !flowContinue(projects).length}}` leaves the second slide
  out when the first one shows every project.
- Outside `renderDeck`, `flowContinue(list)` is the whole list.

### Rules for the template

- `{{FOR … IN flow(…)}}` and `{{END-FOR}}` each need a paragraph of their own,
  and the loop must repeat whole paragraphs. A loop inside one paragraph
  (`{{FOR i IN flow(items)}}{{i}}, {{END-FOR}}`) is rejected.
- All boxes of one list write the same list: `flow(items)` in every box. A
  slide can have several lists, each with its own boxes.
- The boxes need a fixed size. "Shrink text on overflow" is measured with the
  scale PowerPoint stored in the file; "Resize shape to fit text" is ignored,
  the box keeps its size.
- Not supported: vertical text, text that does not wrap, columns inside one
  text box (set on the box or inherited from the layout), and `flow()` in
  tables.
- Text around the loop that takes lines of its own on some slides only must
  use `flowPage` itself, in the same text box. Not measured per slide: a
  variable that an `EXEC` elsewhere on the slide sets from `flowPage`, and
  lines that depend on `flowPages` or `flowRest()`. The list must not depend on
  `flowPage` (`flow(flowPage == 1 ? a : b)`).
- A counter that is not set back in each box (`{{EXEC n = 0}}` before the
  loop) is measured as if it started anew in every box.
- The [linter](https://daborsten.github.io/pptx-templates/template-lint.md) reports `flow()` in a table or within a
  paragraph, several lists in one box and an invalid number of entries.
- Use `slide.modify(modify.renderTemplate(…))`. With `modifyElement()`, the
  layout and master of the slide are not available, and inherited formatting
  falls back to defaults.

### Good to know

- The measurement follows PowerPoint's rules, and the results were checked
  against LibreOffice. PowerPoint and LibreOffice can break a line one word
  apart now and then; where a line is a fraction of a point too wide,
  `flow()` breaks it, so a box rather ends up a little emptier than
  overflowing. Leave a little room at the bottom of the boxes if a line more
  matters.
- Hyphenation, kerning and right-to-left or East Asian line breaking rules
  are not taken into account.
- `flow`, `flowRest`, `flowContinue`, `flowPage` and `flowPages` are built in. The same name
  in your data or in `additionalJsContext` takes precedence.
- To count the slides, `renderDeck` and `countFlowPages` render the slide
  once more. Functions in your data are called again then. Pictures of
  `{{IMAGE}}` are not loaded for the count, since they do not change where
  the text goes: a missing image file is reported when the slide itself is
  rendered, not by `countFlowPages`.

## Hide Slides

Some slides only make sense with the right data: a slide for further
projects when there are more than two, a discount slide for VIP customers.
Write `{{HIDE-SLIDE condition}}` into the **speaker notes** of the slide,
and `renderDeck` leaves the slide out when the condition is true:

```text
{{HIDE-SLIDE projects.length <= 2}}
```

```ts
import fs from 'fs';
import { renderDeck } from 'pptx-templates';

const projects = [{ name: 'Portal' }, { name: 'App' }];

// The slide with the tag in its notes is not in the output
fs.writeFileSync(
  'output/Projects.pptx',
  await renderDeck('templates/Projects.pptx', { projects }),
);
```

The condition is an [expression](https://daborsten.github.io/pptx-templates/template-logic.md#expressions) like the
one of `{{IF …}}`, with the data, `additionalJsContext` and the options of
the render (`strict`, `fixSmartQuotes`, other delimiters, `errorHandler`).
`pptx-templates render` on the command line does the same.

- `{{HIDE-SLIDE}}` without a condition always hides the slide, for example
  a slide that is still being worked on.
- With several tags in the notes, the slide is left out as soon as one of
  them is true.
- The tags are removed from the notes of the output; the rest of the notes
  stays. A paragraph that held nothing but the tag goes as well.
- A hidden slide leaves nothing behind in the output file: neither its
  notes nor its embedded objects.
- When every slide is hidden, the output has no slides.

### Why the speaker notes

The tag decides about the whole slide, not about a piece of text, so it
belongs to the slide once. The notes exist once per slide and are not part
of the design. On the slide itself, in a text box or a table,
`{{HIDE-SLIDE …}}` is removed with a warning and does nothing; the
[linter](https://daborsten.github.io/pptx-templates/template-lint.md) reports it there as `unsupported-location`.
Other tags in the notes are not rendered and stay as they are.

### Copies of a flow() slide

A slide whose [`flow()`](https://daborsten.github.io/pptx-templates/text-flow.md) list needs more than one slide is
repeated by `renderDeck`. The condition is evaluated for each copy, with
`flowPage` (1, 2, …) and `flowPages`:

```text
{{HIDE-SLIDE flowPage > 3}}
```

keeps the first three copies of the slide and leaves out the rest.
Each copy has its own speaker notes and its own copy of the slide's
embedded objects (OLE objects, embedded Excel or Word documents, charts
with their workbooks).

### With addSlide

`renderTemplate` renders one slide and cannot take it out of the deck.
With your own `addSlide` calls, ask `isSlideHidden` first and skip the
slide:

```ts
import { isSlideHidden, modify } from 'pptx-templates';

const data = { projects: [{ name: 'Portal' }] };

if (!(await isSlideHidden('templates/Projects.pptx', 2, data))) {
  pres.addSlide('Projects.pptx', 2, (slide) => {
    slide.modify(modify.renderTemplate(data));
  });
}
```

It takes the options of `renderTemplate`, plus `flowPage` (0-based) and
`flowPages` for a condition that depends on them. `addSlide` copies the
notes as they are, tag included.

### Good to know

- An error in the condition rejects `renderDeck` with a
  `TemplateRenderError` that starts with the slide number
  (`slide 2: {{HIDE-SLIDE check()}}: …`), unless `errorHandler` returns a
  value for it.
- The tag must be in one paragraph of the notes. PowerPoint may split it
  into several runs (spell check); that is fine.
- `flow()` and `flowRest()` in the condition do not distribute anything:
  `flow(list)` is the whole list there.

## In the Browser

`renderDeck` also runs in the browser: bundled with esbuild, Vite, webpack or
the Angular application builder, it takes the template as bytes and returns
the new .pptx as bytes. Nothing is sent to a server, so a page can show a
preview of the deck while the user edits the data.

```ts
import { renderDeck } from 'pptx-templates';

const template = await (await fetch('/templates/Offer.pptx')).arrayBuffer();
const logo = new Uint8Array(await (await fetch('/img/logo.png')).arrayBuffer());

const pptx = await renderDeck(template, { customer: 'Ada', logo });

// pptx is a Uint8Array (a Buffer of the `buffer` package)
const url = URL.createObjectURL(
  new Blob([new Uint8Array(pptx)], {
    type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  }),
);
```

Bundlers pick the browser build through the `browser` field of
pptx-templates' package.json: `path` becomes `path-browserify`, `Buffer` comes
from the `buffer` package, and the files that use Node's `fs`, `zlib` and
`crypto` are replaced by versions without them. No polyfill settings are
needed.

### Repeated previews

Fetch the template once and pass the same `ArrayBuffer` or `Uint8Array`
to each `renderDeck` call. For templates up to 16 MiB, with up to 4 MiB of
unpacked XML, the browser keeps a private snapshot, the opened ZIP and
caches of unpacked and parsed XML. Larger templates are loaded anew on every
call, and one that `untrustedTemplate` rejects is not kept. The 16
templates used last are kept, with up to 4 MiB of XML together. The bytes
are compared on every call, so editing the buffer in place also works.
A new buffer with the same bytes (a template fetched or read again for each
render) finds the template opened before, as long as the buffer it was
last rendered from has not been garbage collected; from then on the new
buffer keeps it. Each render still checks its own limits and trust
settings, evaluates the tags and measures the current data with the
selected fonts.

With native compression, the browser also keeps up to 512 parts from the
last successful render (1 MiB of input in total) and their compressed
bytes. Only byte-identical parts reuse their compression. These parts can
include rendered text. A part with the same bytes as a compressed part of
the template, such as a copied chart or a slide without tags, takes the
template's compressed bytes: the deck has the same parts, compressed a
little differently. Drop references to the template buffer when the preview
closes to let the browser reclaim the cache.

### What works and what does not

Everything `renderDeck` does in Node: tags, conditions and loops, `IMAGE`,
`LINK`, `flow()` and its copies of slides, `{{HIDE-SLIDE …}}`. Also
`countFlowPages`, `isSlideHidden`, `lintTemplate` and the other functions that
take the template as bytes.

Not in the browser, with the error "file paths are not supported in the
browser, pass the bytes":

- a file path as template (`renderDeck('templates/Offer.pptx', …)`),
- `imageRoot` and image values that are file paths: pass the picture's bytes
  or a data URL,
- `fonts` as file or folder paths: pass the fonts as bytes (below),
- `Automizer` with `templateDir`, `outputDir`, `write()` and the fs archive
  mode.

`slide.generate()` (PptxGenJS) is left out of the browser build and fails
with an error there. The CLI and the linter's config and watch mode are
Node only.

### Fonts for flow()

`flow()` measures text with the fonts' real metrics. A web page cannot read
the system fonts, so the browser build measures only with the fonts passed in
`fonts`, as bytes:

```ts
import { renderDeck } from 'pptx-templates';

const font = async (name: string) => ({
  name,
  data: await (await fetch(`/fonts/${name}`)).arrayBuffer(),
});
const fonts = [
  await font('Carlito-Regular.ttf'),
  await font('Carlito-Bold.ttf'),
];

const template = await (await fetch('/templates/Offer.pptx')).arrayBuffer();
const pptx = await renderDeck(template, { items: [] }, { fonts, systemFonts: false });
```

A preview in the browser and the deck a server renders break their lists at
the same entries only when both measure with the same fonts. Give the server
the same font files and `systemFonts: false`: by default, Node also searches
the system font folders, and a font installed there (Calibri on Windows) wins
over its metric twin (Carlito).

`name` is used in messages and to tell fonts apart: two fonts with the same
name but other bytes are two fonts. Keep the same `data` object between
renders, the parsed fonts are cached per object. Do not write another font
into the same buffer: it would be measured as the first one. Pass a new object
instead.

### Untrusted input

A page that renders what its users upload or type should treat the
template, the data and the fonts as untrusted. `renderDeck` checks the data
by itself: text is escaped, link schemes are checked, expressions cannot
reach JavaScript beyond the data. The template is another matter: it is the
root of the new deck, and everything in it is kept. For a template from an
upload, pass `untrustedTemplate: true`:

```ts
import { renderDeck } from 'pptx-templates';

const upload = new Uint8Array(await (await fetch('/upload')).arrayBuffer());
const pptx = await renderDeck(upload, { customer: 'Ada' }, { untrustedTemplate: true });
```

It rejects a template that holds anything that acts when the deck is opened
or clicked, and names all it found in the error. Keep a kind you trust with
`allow`:

| Kind | What |
|---|---|
| `macros` | VBA projects, a macro-enabled content type |
| `activeX` | ActiveX controls |
| `oleObjects` | OLE objects and other embedded documents on slides (charts keep their workbook in any case) |
| `attachedTemplate` | a template the deck is attached to, usually a path on a share |
| `linkedFiles` | files loaded when the deck opens: linked pictures, OLE objects, chart workbooks. A UNC path among them sends the Windows credentials of whoever opens the deck |
| `links` | hyperlinks of the template with a scheme not in `allowedLinkSchemes` |
| `actions` | click actions that start programs, run macros or open files (`ppaction://program`, `macro`, `ole`, `hlinkfile`, `hlinkpres`) |
| `webExtensions` | Office add-ins (web extensions): a task pane can open with the deck and load an add-in from a catalog the template names, also on a share |
| `dtd` | a DTD, which OOXML does not allow |

```ts
import { renderDeck } from 'pptx-templates';

const upload = new Uint8Array(await (await fetch('/upload')).arrayBuffer());
// think-cell charts are OLE objects
const pptx = await renderDeck(upload, {}, { untrustedTemplate: { allow: ['oleObjects'] } });
```

An XML part counts as one whatever its name (`layout2.dat`). It must be in
UTF-8 or UTF-16, as OOXML requires: a part that declares another encoding
than its bytes have is refused, also with `allow`.

`allow` with a kind it does not know fails, so a typo does not turn a
check off. `checkTemplate` lists what `untrustedTemplate` would reject,
without rendering, for example to tell the user what to remove from an
upload:

```ts
import { checkTemplate } from 'pptx-templates';

const upload = new Uint8Array(await (await fetch('/upload')).arrayBuffer());
for (const { feature, part, detail } of await checkTemplate(upload, { allow: ['oleObjects'] })) {
  console.log(`${feature} in ${part}: ${detail}`);
}
```

Neither removes comments, their authors or the document properties, and
neither is a virus scanner for pictures or embedded fonts.

A template that would take too much memory or time is refused, also
without the option. The `limits` option sets how much; each limit can be
raised, `Infinity` turns it off:

| Limit | Default | What |
|---|---|---|
| `xmlPartSize` | 16 MB | bytes of one XML part, by its zip header (XML takes up to 36 times its size once parsed) |
| `xmlTotalSize` | 64 MB | bytes of all XML parts |
| `totalSize` | 4 GB | bytes of all parts |
| `entries` | 100,000 | entries of the zip, counted before it is loaded |
| `evaluationSteps` | 50 million | steps of all template expressions of a deck together |
| `evaluationOutput` | 100 million | characters and list items they produce together |
| `flowPages` | 1000 | copies `flow()` makes of one slide |

```ts
import { renderDeck } from 'pptx-templates';

const template = new Uint8Array(await (await fetch('/templates/Catalog.pptx')).arrayBuffer());
const pptx = await renderDeck(template, { items: [] }, {
  limits: { xmlTotalSize: 256 * 1024 ** 2, flowPages: Infinity },
});
```

A part counts as XML by its name (`.xml`, `.rels`, `.vml`) or because it
starts as XML, which includes SVG pictures. A zip whose entry names take more
than 16 MB together, or whose entries share a local header, is always refused.

The evaluation limits include the work of checking `HIDE-SLIDE` in the
notes, measuring `flow()` lists and rendering the output. The expression
that exceeds either limit fails, even if it is the last tag.

`Automizer` takes the zip limits the same way: `new Automizer({ limits })`.
The defaults are exported as `DEFAULT_LIMITS`.

A part that inflates to more than its zip header says (a zip bomb with a
false size) is always stopped while it inflates. Font files are read
without a size limit; one whose tables overlap, so that its faces read the
same bytes again and again, is refused.

Error messages quote the template and the data. Show them with
`textContent`, never with `innerHTML`.

### Limits

- Logging and `allowedLinkSchemes` follow each render through
  `AsyncLocalStorage` in Node. The browser has none: while two renders with
  different settings run at the same time, neither sees its logger or link
  schemes; they log to the console and allow the default schemes only, so
  a link that needs `allowedLinkSchemes` fails. One render at a time works
  as in Node.
- Loading JSZip in a page installs `setImmediate` on `window`, JSZip's
  polyfill for its own scheduling.
- The browser uses `DecompressionStream` to read deflated parts and
  `CompressionStream` to pack the .pptx. Each falls back to JSZip when
  raw deflate is unavailable. The slides are the same as in Node, though
  the ZIP bytes can differ.

## Shape Geometry

Every shape and picture in PowerPoint has a geometry: a rectangle, an
ellipse, a heart, one of about 190 presets. With a picture, the geometry is
the mask the picture is cropped to (PowerPoint: *Crop to Shape*). Two
`modify.*` helpers change it. They work on `<p:sp>` (shapes) and `<p:pic>`
(pictures).

```ts
import { modify } from 'pptx-templates';

pres.addSlide('SlideWithImages.pptx', 2, (slide) => {
  // Crop a picture to an ellipse
  slide.modifyElement('imagePNG', modify.setGeometry('ellipse'));

  // Any preset, with the raw adjust values (the yellow handles)
  slide.modifyElement('imageJPG', modify.setGeometry('star5', { adj: 30000 }));

  // Rounded corners: in percent, px, pt, cm or mm
  slide.modifyElement('imagePNGduotone', [
    modify.setCornerRadius('12px'),
    // Border: setOutline, width in EMU (1pt = 12700)
    modify.setOutline({
      weight: 25400,
      color: { type: 'srgbClr', value: '1F4E79' },
    }),
  ]);
});
```

### `modify.setGeometry(shape, adjustments?)`

Replaces the preset or custom geometry of the element with `shape`.
`shape` is any name of the DrawingML spec (`ShapePresets` holds the full
list), e.g. `'rect'`, `'roundRect'`, `'ellipse'`, `'triangle'`, `'hexagon'`,
`'star5'`, `'heart'`, `'cloud'`, `'flowChartDocument'`.

`adjustments` sets the adjust values of the shape, keyed by guide name, e.g.
`{ adj: 25000 }`. Names and value ranges depend on the shape. Most are in
1/100000 of the shorter side, so `25000` is 25 %. Without `adjustments`,
the shape uses PowerPoint's defaults. Guides you leave out get their
default value, because PowerPoint asks to repair a file that lists only some
of them (`star5` with only `adj` is written as `adj`, `hf`, `vf`). A guide
name the shape does not have is an error.

### `modify.setCornerRadius(radius, shape?)`

Rounds the corners. The radius is measured on the shorter side of the
element and capped at half of it.

| `radius` | Meaning |
|---|---|
| `0.5` (number) | Centimeters, as in docx-templates |
| `'10%'` | Percent of the shorter side. `'50%'` makes the short sides fully round |
| `'12px'` | CSS pixels at 96 dpi (1px = 9525 EMU) |
| `'4pt'`, `'0.5cm'`, `'5mm'` | Points, centimeters, millimeters |

PPTX stores the radius as a fraction of the shorter side, not as a
length. `px`, `pt`, `cm` and `mm` are converted with the size the element
has when the callback runs. If you resize the element afterwards, the
corners scale with it. Absolute units need an element with its own size; a
placeholder that inherits its size from the layout only takes a percentage.

`shape` picks the rounded preset:

| `shape` | Corners |
|---|---|
| `'roundRect'` (default) | all four |
| `'round1Rect'` | top right |
| `'round2SameRect'` | top two |
| `'round2DiagRect'` | top left and bottom right |
| `'snipRoundRect'` | top left round, top right cut |

Without `shape`, an element that already has one of these presets keeps it
and only its radius changes; any other element becomes a `roundRect`.

### Borders

Borders are the outline of the shape, set with `modify.setOutline` (see
[Helpers](https://daborsten.github.io/pptx-templates/helpers.md)). On a cropped picture, the border follows the
geometry, so an ellipse gets a round border.

### In templates

The `{{IMAGE}}` tag of [Template Logic](https://daborsten.github.io/pptx-templates/template-logic.md#images) takes the
same options as docx-templates: `shape`, `cornerRadius`, `shapeAdjustments`
and `border`.

```text
{{IMAGE ({ data: logo, extension: '.png', width: 4, cornerRadius: '10%', border: { color: '#1f4e79', width: 2 } })}}
```

## Template Linter

A mistake in a [template](https://daborsten.github.io/pptx-templates/template-logic.md) usually shows up only when you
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

### Command line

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
| `unsupported-location` | error | `IMAGE` in a table cell, `IMAGE` in a placeholder that inherits its position from the layout, `ELSE` that spans table rows, [`flow()`](https://daborsten.github.io/pptx-templates/text-flow.md) in a table, within a paragraph or over several lists in one text box |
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

## Modify Tables

You can use a PowerPoint table and add/modify data and style. It is also possible to add rows and columns and to style cells.

```ts
const pres = automizer
  .loadRoot(`RootTemplate.pptx`)
  .load(`SlideWithTables.pptx`, 'tables');

const result = await pres.addSlide('tables', 3, (slide) => {
  slide.modifyElement('TableWithEmptyCells', [
    modify.setTable({
      // Use an array of rows to insert data.
      // use `label` key for your information only
      body: [
        { label: 'item test r1', values: ['test1', 10, 16, 12, 11] },
        { label: 'item test r2', values: ['test2', 12, 18, 15, 12] },
        { label: 'item test r3', values: ['test3', 14, 12, 11, 14] },
      ],
    }),
  ]);
});
```

Note that the table has to be a **native table** in the template — a grouped-shape "fake table" cannot be filled with `setTable`.

A `\n` in a cell value is a line break within the cell (`\v`, what PowerPoint
uses for Shift+Enter, works the same). It becomes a soft break (`<a:br/>`) in
the cell's paragraph, and every line keeps the cell's text style:

```ts
slide.modifyElement('TableDefault', [
  modify.setTable({
    body: [{ label: 'head', values: ['Stick\n(solid)', 'Spray'] }],
  }),
]);
```

A `background` in a cell's `styles` replaces the fill of the cell, whatever kind
it is in the template; borders keep their color. A new border without a `color`
is drawn in the theme's text color.

Data that is **narrower** than the template table trims the table to the data:
surplus grid columns and their cells are removed. Data that is **wider**
than the template adds cells by cloning the row's last cell *after* it was
filled, so a per-cell style applied to that neighbour (colour, bold) carries over
into the added column. Size template tables to the largest column count you fill,
or grow them with `expand` (below) before filling.

A data row may have **fewer values** than the others. The template's cells
without a value keep their text; pass `''` or `null` to clear them. Only where
the template's row has no cell, an empty clone of its last cell is added.

### Table helpers

`ModifyTableHelper` provides rich control over existing tables.

- Fill table data and auto-adjust size

```ts
slide.modifyElement('MyTable', [
  ModifyTableHelper.setTable({
    body: [
      { label: 'r1', values: ['A', 1] },
      { label: 'r2', values: ['B', 2] },
    ],
  }),
]);
```

- Expand rows/columns by tag before filling

```ts
slide.modifyElement('MyTable', [
  ModifyTableHelper.setTable(
    {
      body: [ /* ... */ ],
    },
    {
      expand: [
        { tag: '<<ROW>>', count: 3, mode: 'row' },
        { tag: '<<COL>>', count: 2, mode: 'column' },
      ],
      adjustHeight: true,
      adjustWidth: true,
    }
  ),
]);
```

- Set fixed row heights / column widths

```ts
slide.modifyElement('MyTable', [
  ModifyTableHelper.updateRowHeight(0, CmToDxa(1)),
  ModifyTableHelper.updateColumnWidth(1, CmToDxa(3)),
]);
```

- Apply a table style and header/column banding flags

```ts
slide.modifyElement('MyTable', [
  ModifyTableHelper.setTableStyle('TableStyleMedium2', [
    'firstRow', 'bandRow',
  ]),
]);
```

Additional convenience methods:

- `ModifyTableHelper.setTableData(data)` – just set data without sizing
- `ModifyTableHelper.adjustHeight(data)` / `adjustWidth(data)` – recompute sizes only

### Find out more

- [Modify and style table cells](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-existing-table.test.ts)
- [Insert data into table with empty cells](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-existing-table-create-text.test.ts)

## Modify Charts

All data and styles of a chart can be modified. Please note that if your template contains more data than your data object, Automizer will remove these extra nodes. Conversely, if you provide more data, new nodes will be cloned from the first existing one in the template.

Note that the chart has to be a **native chart** in the template.

An empty `categories` array empties the chart: no point of the template is left.
Series with the same label are fine on the slide; in the embedded workbook, whose
table needs unique column names, the second `Total` is called `Total2`.

```ts
// Modify an existing chart on an added slide.
pres.addSlide('charts', 2, (slide) => {
  slide.modifyElement('ColumnChart', [
    // Use an object like this to inject the new chart data.
    // Additional series and categories will be copied from
    // previous sibling.
    modify.setChartData({
      series: [
        { label: 'series 1' },
        { label: 'series 2' },
        { label: 'series 3' },
      ],
      categories: [
        { label: 'cat 2-1', values: [50, 50, 20] },
        { label: 'cat 2-2', values: [14, 50, 20] },
        { label: 'cat 2-3', values: [15, 50, 20] },
        { label: 'cat 2-4', values: [26, 50, 20] },
      ],
    }),
  ]);
});
```

Find out more about modifying charts:

- [Modify chart axis](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-chart-axis.test.ts)
- [Dealing with bubble charts](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-chart-bubbles.test.ts)
- [Vertical line charts](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-chart-vertical-lines.test.ts)
- [Style chart series and data points](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-existing-chart-styled.test.ts)

### Modify Extended Charts

If you need to modify extended chart types, such like waterfall or map charts, you need to use `modify.setExtendedChartData`.

```ts
// Add and modify a waterfall chart on slide.
pres.addSlide('charts', 2, (slide) => {
  slide.addElement('ChartWaterfall.pptx', 1, 'Waterfall 1', [
    modify.setExtendedChartData(<ChartData>{
      series: [{ label: 'series 1' }],
      categories: [
        { label: 'cat 2-1', values: [100] },
        { label: 'cat 2-3', values: [50] },
        { label: 'cat 2-4', values: [-40] },
        // ...
      ],
    }),
  ]);
});
```

### Additional chart modifiers

Besides `modify.setChartData` and `modify.setExtendedChartData`, the `modify` namespace exposes a number of helpers to fine-tune chart appearance and special chart types. Each of them returns a modification callback that can be passed to `slide.modifyElement()`.

- Chart title (requires an already existing, manually edited title)

```ts
slide.modifyElement('ColumnChart', [modify.setChartTitle('My new title')]);
```

- Axis range and number format. Only manually scaled (non-"Auto") min/max values can be altered.

```ts
slide.modifyElement('ColumnChart', [
  modify.setAxisRange({
    axisIndex: 0, // index of c:valAx, defaults to 0
    min: 0,
    max: 100,
    majorUnit: 20,
    minorUnit: 5,
    formatCode: '0.0',
    sourceLinked: false,
  }),
]);
```

- Legend position and visibility. Legend coordinates are shares of the chart coordinates (e.g. `w: 0.5` means "half of chart width").

```ts
slide.modifyElement('ColumnChart', [
  // move/resize the legend
  modify.setLegendPosition({ x: 0.8, y: 0.1, w: 0.2, h: 0.3 }),
  // set legend coordinates to zero so a user can maximize it easily
  modify.minimizeChartLegend(),
  // completely remove the legend (PowerPoint will maximize the chart space)
  modify.removeChartLegend(),
]);
```

- Plot area. Requires a `c:manualLayout` element, which only exists if the plot area was edited manually in PowerPoint before. Coordinates are shares of the chart coordinates.

```ts
slide.modifyElement('ColumnChart', [
  modify.setPlotArea({ x: 0.1, y: 0.1, w: 0.8, h: 0.8 }),
]);
```

- Data labels. Attributes you leave out keep the value of the template.

```ts
import { LabelPosition } from 'pptx-templates';

slide.modifyElement('ColumnChart', [
  // format the data labels of all series (or a single series by index)
  modify.setDataLabelAttributes({
    applyToSeries: 0, // omit to apply to all series
    dLblPos: LabelPosition.OutsideEnd,
    formatCode: '0.0%',
    sourceLinked: false,
    showVal: true,
    showSerName: false,
    showCatName: false,
    showPercent: false,
    showLegendKey: false,
  }),
  // or remove all data labels
  modify.removeDataLabels(),
]);
```

- Waterfall total column. Mark the last column (or a specific index) of an extended waterfall chart as a total.

```ts
slide.modifyElement('Waterfall 1', [
  modify.setWaterFallColumnTotalToLast(), // or pass an index, e.g. (3)
]);
```

- Special chart types. Use dedicated modifiers for scatter, combo, bubble and vertical line charts. They accept the same `ChartData` object as `setChartData`.

```ts
slide.modifyElement('ScatterChart', [modify.setChartScatter(chartData)]);
slide.modifyElement('ComboChart', [modify.setChartCombo(chartData)]);
slide.modifyElement('BubbleChart', [modify.setChartBubbles(chartData)]);
slide.modifyElement('VerticalLineChart', [
  modify.setChartVerticalLines(chartData),
]);
```

### Read chart data

The `read` namespace provides callbacks to read information out of a chart without modifying it. They populate the object you pass in (see `__tests__/read-chart-data.test.js`).

```ts
import { read, WorkbookData, ChartInfo } from 'pptx-templates';

const workbookData: WorkbookData = [];
const chartInfo: ChartInfo = { series: [] };

slide.modifyElement('ColumnChart', [
  // read the raw rows of the embedded workbook into workbookData
  // (an empty cell is null)
  read.readWorkbookData(workbookData),
  // read series colors and the detected chart type into chartInfo
  read.readChartInfo(chartInfo),
]);
```

## Modify Images

`pptx-templates` can extract images from loaded .pptx template files and add to your output presentation. You can use shape modifiers (e.g. for size and position) on images, too. Additionally, it is possible to load external media files directly and update relation `Target` of an existing image. This works on both, existing or added images.

```ts
const automizer = new Automizer({
  // ...
  // Specify a directory to import external media files from:
  mediaDir: `path/to/media`,
});

const pres = automizer
  .loadRoot(`RootTemplate.pptx`)
  // load one or more files from mediaDir
  .loadMedia([`feather.png`, `test.png`] /* or use a custom dir */)
  // and/or use a custom dir
  .loadMedia(`icon.png`, 'path/to/icons')
  .load(`SlideWithImages.pptx`, 'images');

pres.addSlide('images', 2, (slide) => {
  slide.modifyElement('imagePNG', [
    // Override the original media source of element 'imagePNG'
    // by an imported file:
    ModifyImageHelper.setRelationTarget('feather.png'),

    // You might need to update size
    ModifyShapeHelper.setPosition({
      w: CmToDxa(5),
      h: CmToDxa(3),
    }),
  ]);
});
```

Media can also come from memory instead of `mediaDir`:
`automizer.loadMediaBuffer('chart.png', myImageBuffer)` registers a `Buffer`
under a filename, usable with `setRelationTarget` like any loaded file.

Note: media loading requires the root template to be loaded first. An image that is imported more than once (e.g. a logo on several slides) is stored only once in the output file — identical media files are always shared.

This will also auto-crop the image to the new width and height,
based on the container aspect ratio, derived from the original image
and using the new image width and height based on the files loaded into
the presentation media folder using .loadMedia():

```ts
pres.addSlide('images', 2, (slide) => {
  slide.modifyElement('Image Placeholder', [
    ModifyImageHelper.setRelationTargetCover('feather.png', pres),
  ]);
});
```

### Image helpers

Swap images and apply duotone overlays.

```ts
// Point an existing image to a different media file loaded via .loadMedia()
slide.modifyElement('Image Placeholder', [
  ModifyImageHelper.setRelationTarget('feather.png'),
]);

// Auto-crop to cover based on new image aspect ratio (uses template media)
slide.modifyElement('Image Placeholder', [
  ModifyImageHelper.setRelationTargetCover('feather.png', pres),
]);

// Duotone overlay on images/icons
slide.modifyElement('Icon', [
  ModifyImageHelper.setDuotoneFill({
    color: { type: 'srgbClr', value: '00AAFF' },
    tint: 70000, // 0-100000
    satMod: 90000, // 0-100000
  }),
]);
```

### Find out more

- [Add external image](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/add-external-image.test.ts)
- [Modify duotone color overlay for images](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-image-duotone.test.ts)
- [Swap image source on a slide master](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/modify-master-external-image.test.ts)

## Slide Masters and Layouts

`pptx-templates` supports importing slide masters and their associated slide layouts into the output presentation, modifying the masters and layouts that are already in the root template in place, and removing a master together with its layouts. Individual layouts cannot be imported on their own — a layout always comes with its master. A modification on a slideMaster appears on all related slideLayouts.

Please be aware that importing slide layouts containing complex content, such as charts and images, is currently not supported. For instance, if a slide layout includes an icon that is not present on the slide master, this icon will break when the slide master is auto-imported into an output presentation. To avoid this issue, ensure that all images and charts are placed exclusively on a slide master and not on a slide layout.

### Import and modify slide Masters

You can import, modify and use one or more slideMasters and the related slideLayouts.

To specify the target index of the required slide master to import, you need to count slideMasters in your _template_ presentation.
To specify another slideLayout for an added output slide, you need to count slideLayouts in your _output_ presentation.

To add and modify shapes on a slide master, please take a look at [Find and Modify Shapes](https://daborsten.github.io/pptx-templates/selectors.md#find-and-modify-shapes) — masters use the same selectors and modifiers as slides.

```ts
// Import another slide master and all its slide layouts.
// Index 1 means, you want to import the first of all masters:
pres.addMaster('SlidesWithAdditionalMaster.pptx', 1, (master) => {
  // Modify a certain shape on the slide master:
  master.modifyElement(
    `MasterRectangle`,
    ModifyTextHelper.setText('my text on master'),
  );
  // Add a shape from an imported templated to the current slideMaster.
  master.addElement('SlideWithShapes.pptx', 1, 'Cloud 1');
});
```

Any imported slideMaster will be appended to the existing ones in the root template. If you have already e.g. one master with five layouts, and you import a new master coming with seven slide layouts, the first new layout will be #6.

```ts
// Import a slideMaster and its slideLayouts:
pres.addMaster('SlidesWithAdditionalMaster.pptx', 1);

// Add a slide and switch to another layout:
pres.addSlide('SlidesWithAdditionalMaster.pptx', 3, (slide) => {
  // use another master, e.g. the imported one from 'SlidesWithAdditionalMaster.pptx'
  // You need to pass the index of the desired layout after all
  // related layouts of all imported masters have been added to rootTemplate.
  slide.useSlideLayout(12);
});

// It is also possible to use the original slideLayout of any added slide:
pres.addSlide('SlidesWithAdditionalMaster.pptx', 3, (slide) => {
  // To use the original master from 'SlidesWithAdditionalMaster.pptx',
  // we can skip the argument:
  slide.useSlideLayout();
  // This will also auto-import the original slideMaster, if not done already,
  // and look for the created index of the source slideLayout.
});
```

### Select a layout by name

Instead of counting layouts in the output, you can address a layout by its
name — the name PowerPoint shows in the layout gallery and in "Rename Layout"
— and, if needed, by the name of its master and by the template it came
from. Pass an object to `useSlideLayout`:

```ts
pres.addSlide('SlideWithShapes.pptx', 1, (slide) => {
  // A layout of the root template, by name. Nothing is imported.
  slide.useSlideLayout({ layout: 'Nur Titel', template: 'root' });
});

pres
  .addMaster('SlidesWithAdditionalMaster.pptx', 1)
  .addMaster('SlidesWithAdditionalMaster.pptx', 2)
  .addSlide('SlidesWithAdditionalMaster.pptx', 3, (slide) => {
    // Both imported masters (and the root master) have a layout named
    // 'Titel und Inhalt': name the master to pick one.
    slide.useSlideLayout({ master: 'Orange Design', layout: 'Titel und Inhalt' });
  })
  .addSlide('SlidesWithAdditionalMaster.pptx', 3, (slide) => {
    // Only layouts imported from a given template:
    slide.useSlideLayout({
      layout: 'Nur Titel',
      template: 'SlidesWithAdditionalMaster.pptx',
    });
  });
```

How the selector (`SlideLayoutSelector`) is resolved:

- `layout` is compared exactly (including line breaks) with the layout's
  name in the output presentation.
- `master` is the master's name as PowerPoint shows it in the layout
  gallery: the name of the master's theme, or the master's own name if it
  has one. Renaming a master in PowerPoint's Slide Master view renames its
  theme.
- `template` restricts the lookup: `'root'` means the layouts of the root
  template as loaded; the alias of a loaded template means the layouts that
  were imported from it (with `addMaster` or by auto-import). Without
  `template`, every master in the output is searched — root and imported.
- The selector is resolved against the output at write time, after all
  masters have been imported; it never imports a master itself. Import the
  masters you need first (or use the no-argument form, which imports the
  source slide's own master).
- No matching layout, or more than one, rejects `write()` with a
  `SlideLayoutNotFoundError` whose message lists the available (or the
  ambiguous) layouts as `"<master> / <layout>"`. With
  `continueOnError: true` the error is logged and the slide keeps its
  current layout.

A plain string still works as before — `slide.useSlideLayout('Nur Titel')`
imports the source slide's master and looks the name up among the imported
layouts — and now falls back to the root template's own layouts when the
name is not found there. If the name is ambiguous, the first match wins and
a warning names the candidates; use the object form to pick one.

### Modify masters and layouts of the root template in place

Text, logos or other shapes that live on a master of the root template can
be edited without importing a copy: `pres.modifyMaster(n, callback)` applies
the same `modifyElement` / `addElement` / `removeElement` vocabulary as
`addMaster` to the root's own master. The master keeps its number, no part is
added, and every slide using it keeps using it. `pres.modifyLayout(n,
callback)` does the same for a single slide layout.

```ts
pres
  .loadRoot('SlidesWithAdditionalMaster.pptx')
  .load('SlideWithShapes.pptx')
  // the first master of the root template, as loaded:
  .modifyMaster(1, (master) => {
    master.modifyElement('MasterRectangle', ModifyTextHelper.setText('Customer name'));
    master.addElement('SlideWithShapes.pptx', 1, 'Cloud 1');
    master.removeElement('Rechteck 6');
  })
  // the first layout of the root template, as loaded:
  .modifyLayout(1, (layout) => {
    layout.modifyElement('Titel 1', ModifyTextHelper.setText('Title placeholder'));
  });
```

- `n` is the 1-based number of `ppt/slideMasters/slideMaster<n>.xml` /
  `ppt/slideLayouts/slideLayout<n>.xml` in the root template as loaded — the
  order of PowerPoint's Slide Master view. Masters imported with `addMaster`
  are modified through their own callback instead.
- Deferred like everything else: the modifications run on `write()` before
  the slides are written, in call order with `addMaster` imports. Several
  `modifyMaster` calls for the same number share one queue.
- A number that does not exist in the root template rejects `write()`.
- An image replaced on a master (`ModifyImageHelper.setRelationTarget`) is
  copied into the archive like on a slide.

### Remove a slide master

`pres.removeMaster(n)` removes master `n` of the root template with its
layouts, its theme (unless another part — usually the presentation itself,
for the first theme — still refers to it), their relationships and their
entries in `ppt/presentation.xml` and `[Content_Types].xml`:

```ts
pres
  .loadRoot('SlidesWithAdditionalMaster.pptx')
  .load('SlideWithShapes.pptx')
  .addSlide('SlideWithShapes.pptx', 1, (slide) => {
    // this slide used a layout of master 1: switch it to master 2 first
    slide.useSlideLayout(13);
  })
  .removeMaster(1);
```

- Runs on `write()` after all slides have been written, so layout switches
  are in effect. If a slide of the output still uses one of the master's
  layouts, `write()` rejects and names the slide and layout; point the
  slide at another layout with `useSlideLayout()` first, or drop the root
  template's own slides with `removeExistingSlides: true`.
- The remaining masters and layouts keep their file numbers; the master and
  layout ids in `presentation.xml` are renumbered as usual (starting at
  2147483648, the smallest id PowerPoint accepts).
- Media used only by the removed master and layouts stays in the archive
  unless `cleanup: true` is set.

Please notice: If your root template and your imported slides have an equal structure of slideMasters and slideLayouts, it won't be necessary to add slideMasters manually.

If you have trouble with messed up slideMasters, and if you don't worry about the impact on performance, you can try and set `autoImportSlideMasters: true` to always import all required files:

```ts
import { Automizer } from 'pptx-templates';

const automizer = new Automizer({
  // ...

  // Always use the original slideMaster and slideLayout of any
  // imported slide:
  autoImportSlideMasters: true,
  // ...
});
```

## Generate shapes with PptxGenJS

This library wraps around [PptxGenJS](https://github.com/gitbrent/PptxGenJS) to generate shapes from scratch. It is possible to use the `PptxGenJS` wrapper to generate shapes on a slide.

Here's an example of how to use `pptxGenJS` to add a text shape to a slide:

```ts
pres.addSlide('empty', 1, (slide) => {
  // Use PptxGenJS to add text from scratch:
  slide.generate((pptxGenJSSlide) => {
    pptxGenJSSlide.addText('Test 1', {
      x: 1,
      y: 1,
      h: 5,
      w: 10,
      color: '363636',
    });
  }, 'custom object name');
});
```

You can as well create charts with `pptxGenJS`:

```ts
const dataChartAreaLine = [
  {
    name: 'Actual Sales',
    labels: ['Jan', 'Feb', 'Mar'],
    values: [1500, 4600, 5156],
  },
  {
    name: 'Projected Sales',
    labels: ['Jan', 'Feb', 'Mar'],
    values: [1000, 2600, 3456],
  },
];

pres.addSlide('empty', 1, (slide) => {
  // Use PptxGenJS to add generated content from scratch:
  slide.generate((pSlide, pptxGenJs) => {
    pSlide.addChart(pptxGenJs.ChartType.line, dataChartAreaLine, {
      x: 1,
      y: 1,
      w: 8,
      h: 4,
    });
  });
});
```

Note: inside `generate`, coordinates and sizes are in **inches** (PptxGenJS
convention) — unlike `modify.setPosition`, which uses EMU/DXA values (see the
[units reference](https://daborsten.github.io/pptx-templates/helpers.md#units-reference)).

You can use the following functions to generate shapes with `pptxGenJS`:

- addChart
- addImage
- addShape
- addTable
- addText

### Create a new hyperlinked text shape

It is also possible to create a new hyperlink from scratch with the `pptxGenJS` wrapper. This is useful if you want to add hyperlinks to shapes that are not part of the template. (To manage hyperlinks on *existing* template shapes, see [Hyperlink Management](https://daborsten.github.io/pptx-templates/hyperlinks.md).)

```ts
// Generate a new text shape pointing to an external site
slide.generate((pptxGenJSSlide) => {
  pptxGenJSSlide.addText(`External Link`, {
    hyperlink: { url: 'https://github.com' },
    x: 1,
    y: 1,
    w: 2.5,
    h: 0.5,
    fontSize: 12,
  });
});

// Or generate an internal hyperlink
slide.generate((pptxGenJSSlide) => {
  pptxGenJSSlide.addText(`Go to slide 3`, {
    hyperlink: { slide: 3 },
    x: 1,
    y: 1,
    w: 2.5,
    h: 0.5,
    fontSize: 12,
  });
});
```

See a complete example on [how to add a chart from scratch](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/generate-pptxgenjs-charts.test.ts).

## Hyperlink Management

PowerPoint presentations often use hyperlinks to connect to external websites or internal slides. The `pptx-templates` provides simple and powerful functions to manage hyperlinks in your presentations.

### Add Hyperlinks to existing shapes

You can add hyperlinks to template text shapes using the `addHyperlink` helper function. The function accepts either a URL string for external links or a slide number for internal slide links:

```ts
import { XmlElement } from 'pptx-templates';

// Add an external hyperlink
slide.modifyElement('TextShape', modify.addHyperlink('https://example.com'));

// Add an internal slide link (to slide 3)
slide.modifyElement('TextShape', (element: XmlElement, relation?: XmlElement) => {
  modify.addHyperlink(3)(element, relation);
});
```

The `addHyperlink` function will automatically detect whether the target is an external URL or an internal slide number and set up the appropriate relationship type and attributes.

#### Slide links of a template

Slides are numbered anew in the output. `addSlide()` and `addElement()` point a
slide link of the template at the first copy of its slide, wherever that is. If
that slide was not added, the link keeps its number, like `addHyperlink(2)`, and
is removed if the output has no slide of that number.

### Allowed link schemes

New external links may use `http`, `https`, `mailto` and `tel`. Any other
target makes `write()` fail: `javascript:`, `file:`, UNC paths (`\\host\share`),
relative paths and app protocols such as `ms-msdt:`. A click on such a link can
start a program or send the user's Windows credentials to another host. Links
already in a template are copied unchecked; `renderDeck` checks them with
`untrustedTemplate: true` (see [untrusted input](https://daborsten.github.io/pptx-templates/browser.md#untrusted-input)).

Allow more schemes with `allowedLinkSchemes`. `'file'` also allows targets
without a scheme:

```ts
const automizer = new Automizer({
  templateDir: 'templates',
  allowedLinkSchemes: ['file'],
});
```

The check covers `addHyperlink`, `setHyperlinkTarget`, links in MultiText and
HTML text, and `{{LINK}}`. Shapes from `slide.generate()` are not checked.

### Update or remove existing hyperlinks

Use `modify.setHyperlinkTarget` to change the target of a hyperlink that already exists on a shape. The second argument controls whether the new target is external (default, `true`) or an internal slide link (`false`):

```ts
// Point an existing hyperlink to a new external URL
slide.modifyElement('TextShape', modify.setHyperlinkTarget('https://example.com'));

// Point an existing hyperlink to an internal slide (e.g. slide 5)
slide.modifyElement('TextShape', modify.setHyperlinkTarget(5, false));
```

Use `modify.removeHyperlink` to strip the hyperlink from a shape while keeping its text:

```ts
slide.modifyElement('TextShape', modify.removeHyperlink());
```

### Related

- To create a **new** hyperlinked shape from scratch, use the PptxGenJS wrapper — see [Generate shapes with PptxGenJS](https://daborsten.github.io/pptx-templates/generation.md#create-a-new-hyperlinked-text-shape).
- Inline hyperlinks inside generated text (external targets or slide numbers) are also supported by the [MultiText/HTML text helpers](https://daborsten.github.io/pptx-templates/text.md#text-helpers-multitexthtml).

## Slide Management

### Remove elements from a slide

You can as well remove elements from slides.

```ts
// Remove existing charts, images or shapes from added slide.
pres
  .addSlide('charts', 2, (slide) => {
    slide.removeElement('ColumnChart');
  })
  .addSlide('images', 2, (slide) => {
    slide.removeElement('imageJPG');
    slide.removeElement('Textfeld 5');
    slide.addElement('images', 2, 'imageJPG');
  });
```

### Loop through the slides of a presentation

If you would like to modify elements in a single .pptx file, it is important to know that `pptx-templates` is not able to directly "jump" to a shape to modify it — see [the template/root model](https://daborsten.github.io/pptx-templates/concepts.md#the-templateroot-model) for how it works internally.

In case you need to apply modifications to the root template, you need to load it as a normal template:

```ts
import {
  Automizer,
  CmToDxa,
  ISlide,
  ModifyColorHelper,
  ModifyShapeHelper,
  ModifyTextHelper,
} from 'pptx-templates';

const run = async () => {
  const automizer = new Automizer({
    templateDir: `path/to/pptx-templates`,
    outputDir: `path/to/pptx-output`,
    // this is required to start with no slides:
    removeExistingSlides: true,
  });

  let pres = automizer
    .loadRoot(`SlideWithShapes.pptx`)
    // We load it twice to make it available for modifying slides.
    // Defining a "name" as the second parameter makes it a little easier
    .load(`SlideWithShapes.pptx`, 'myTemplate');

  // This is brand new: get useful information about loaded templates:
  const myTemplates = await pres.getInfo();
  const mySlides = myTemplates.slidesByTemplate(`myTemplate`);

  // Feel free to create some functions to pre-define all modifications
  // you need to apply to your slides.
  type CallbackBySlideNumber = {
    slideNumber: number;
    callback: (slide: ISlide) => void;
  };
  const callbacks: CallbackBySlideNumber[] = [
    {
      slideNumber: 2,
      callback: (slide: ISlide) => {
        slide.modifyElement('Cloud', [
          ModifyTextHelper.setText('My content'),
          ModifyShapeHelper.setPosition({
            h: CmToDxa(5),
          }),
          ModifyColorHelper.solidFill({
            type: 'srgbClr',
            value: 'cccccc',
          }),
        ]);
      },
    },
  ];
  const getCallbacks = (slideNumber: number) => {
    return callbacks.find((callback) => callback.slideNumber === slideNumber)
      ?.callback;
  };

  // We can loop all slides and apply the callbacks if defined
  mySlides.forEach((mySlide) => {
    pres.addSlide('myTemplate', mySlide.number, getCallbacks(mySlide.number));
  });

  // This will result in an output presentation containing all slides of "SlideWithShapes.pptx"
  pres.write(`myOutputPresentation.pptx`).then((summary) => {
    console.log(summary);
  });
};

run().catch((error) => {
  console.error(error);
});
```

### Quickly get all slide numbers of a template

When calling `pres.getInfo()`, it will gather information about all elements on all slides of all templates. In case you just want to loop through all slides of a certain template, you can use this shortcut:

```ts
const slideNumbers = await pres
  .getTemplate('myTemplate.pptx')
  .getAllSlideNumbers();

for (const slideNumber of slideNumbers) {
  // do the thing
}
```

### Sort output slides

There are three ways to arrange slides in an output presentation.

1. By default, all slides will be appended to the existing slides in your root template. The order of `addSlide` calls will define slide sorting in the output presentation.

2. You can alternatively remove all existing slides by setting the `removeExistingSlides` flag to true. The first slide added with `addSlide` will be first slide in the output presentation. If you want to insert slides from root template, you need to load it a second time.

```ts
import { Automizer } from 'pptx-templates';

const automizer = new Automizer({
  templateDir: `my/pptx/templates`,
  outputDir: `my/pptx/output`,

  // truncate root presentation and start with zero slides
  removeExistingSlides: true,
});

let pres = automizer
  .loadRoot(`RootTemplate.pptx`)
  // We load this twice to make it available for sorting slides
  .load(`RootTemplate.pptx`, 'root')
  .load(`SlideWithShapes.pptx`, 'shapes')
  .load(`SlideWithGraph.pptx`, 'graph');

pres
  .addSlide('root', 1) // First slide will be taken from root
  .addSlide('graph', 1)
  .addSlide('shapes', 1)
  .addSlide('root', 3) // Third slide from root will be appended
  .addSlide('root', 2); // Second and third slide will switch position

pres.write(`mySortedPresentation.pptx`).then((summary) => {
  console.log(summary);
});
```

3. Use `sortSlides`-callback
   You can pass an array of numbers and create a callback and apply it to `presentation.xml`.
   This will also work without adding slides.

Slides will be appended to the existing slides by slide number (starting from 1). You may find irritating results in case you skip a slide number.

```ts
import { ModifyPresentationHelper } from 'pptx-templates';

//
// You may truncate root template or you may not
// ...

// It is possible to skip adding slides, try sorting an unmodified presentation
pres
  .addSlide('charts', 1)
  .addSlide('charts', 2)
  .addSlide('images', 1)
  .addSlide('images', 2);

const order = [3, 2, 4, 1];
pres.modify(ModifyPresentationHelper.sortSlides(order));
```

## Helper Utilities

This section documents handy helpers exposed by `pptx-templates` that provide extra capabilities. You can import helpers directly from the package:

```ts
import {
  ModifyShapeHelper,
  ModifyTableHelper,
  ModifyCleanupHelper,
  ModifyTextHelper,
  ModifyImageHelper,
} from 'pptx-templates';
```

Some helper families are documented with their feature area:

- [Table helpers](https://daborsten.github.io/pptx-templates/tables.md#table-helpers) (`ModifyTableHelper`)
- [Text helpers (MultiText/HTML)](https://daborsten.github.io/pptx-templates/text.md#text-helpers-multitexthtml) (`ModifyTextHelper`)
- [Image helpers](https://daborsten.github.io/pptx-templates/images.md#image-helpers) (`ModifyImageHelper`)

### Shape helpers

Use `ModifyShapeHelper` to quickly adjust common properties of shapes and text frames.

- Solid fill color

```ts
slide.modifyElement('MyShape', [
  // sets the shape's solid fill to theme color "accent6"
  ModifyShapeHelper.setSolidFill,
]);
```

- Outline (line) width, color and dash style

```ts
import { PtToEmu } from 'pptx-templates';

slide.modifyElement('MyShape', [
  ModifyShapeHelper.setOutline({
    weight: PtToEmu(2), // EMU, 1pt = 12700
    color: { type: 'srgbClr', value: 'FF0000' },
    type: 'sysDash', // any a:prstDash value, e.g. solid, dash, dot
  }),
]);
```

Only the given properties are modified. An outline is created if the shape has
none, which is the case whenever it was never overridden in PowerPoint and is
inherited from the theme or shape style. If the outline was explicitly switched
off in PowerPoint, a `weight` alone stays invisible — pass a `color`, too. Use
`ModifyCleanupHelper.removeBorder` to remove an outline.

- Bullet list from strings

```ts
slide.modifyElement('MyTextBox', [
  ModifyShapeHelper.setBulletList(['Item 1', 'Item 2', 'Item 3']),
]);
```

- Replace tagged text (see [Replace tagged text](https://daborsten.github.io/pptx-templates/text.md#replace-tagged-text) for the
  tag concept; the default delimiters are `{{` and `}}`)

```ts
slide.modifyElement('MyTextBox', [
  ModifyShapeHelper.replaceText(
    [
      { replace: 'company', by: { text: 'Globex' } },
      { replace: 'year', by: { text: '2025', style: { isBold: true } } },
    ],
    { openingTag: '{{', closingTag: '}}' },
  ),
]);
```

- Position, size, rotation, rounded corners

```ts
import { CmToDxa } from 'pptx-templates';

slide.modifyElement('MyShape', [
  // set absolute position/size
  ModifyShapeHelper.setPosition({ x: CmToDxa(2), y: CmToDxa(3), w: CmToDxa(6), h: CmToDxa(2) }),
  // update only some props, leave others untouched
  ModifyShapeHelper.updatePosition({ x: CmToDxa(4) }),
  // rotate clockwise in degrees
  ModifyShapeHelper.rotate(15),
  // rounded rectangle corners (0-100000)
  ModifyShapeHelper.roundedCorners(25000),
]);
```

### Cleanup helpers

`ModifyCleanupHelper` helps remove formatting noise from shapes when you need a clean base.

```ts
import { XmlElement } from 'pptx-templates';

slide.modifyElement('MyShape', [
  ModifyCleanupHelper.removeBackground,
  ModifyCleanupHelper.removeBorder,
  ModifyCleanupHelper.removeEffects,
  // text-level cleanup
  ModifyCleanupHelper.clearTextUnderline,
  ModifyCleanupHelper.clearTextBold,
  ModifyCleanupHelper.clearTextSize,
  // remove all explicit text colors …
  (element: XmlElement) => ModifyCleanupHelper.clearTextColor(element),
  // … or pass a color to set a uniform one instead
  (element: XmlElement) =>
    ModifyCleanupHelper.clearTextColor(element, {
      type: 'srgbClr',
      value: 'FF0000',
    }),
]);
```

Other useful helpers include: `removeTextEffects`, `removeFillEffects`, `remove3dEffects`, `removeShadowEffects`, and `removeExtLst`.

### Unit conversion helpers

PowerPoint stores coordinates and sizes in the `dxa` (EMU) unit. Use the exported converters to work with centimeters instead:

```ts
import { CmToDxa, DxaToCm } from 'pptx-templates';

// centimeters -> dxa (e.g. when setting position/size)
const widthInDxa = CmToDxa(6); // 2160000

// dxa -> centimeters (e.g. when reading shape coordinates)
const widthInCm = DxaToCm(2160000); // 6
```

Line weights are usually given in points, use `PtToEmu`/`EmuToPt` for those:

```ts
import { PtToEmu, EmuToPt } from 'pptx-templates';

const weight = PtToEmu(1.5); // 19050
const inPoints = EmuToPt(19050); // 1.5
```

### Generic / debugging helpers

`ModifyHelper` (also available through the `modify` namespace) offers low-level callbacks that are handy for debugging or custom XML tweaks:

```ts
import { modify } from 'pptx-templates';

slide.modifyElement('MyShape', [
  // print the element's XML to the console
  modify.dump,
  // print the related chart XML to the console
  modify.dumpChart,
  // set an attribute on the first matching tag (optionally by index)
  modify.setAttribute('a:off', 'x', 1000000),
]);
```

### Advanced XML helpers (power users)

For advanced scenarios, you can inspect slide XML and relationships. These are considered expert APIs and may change.

Import them from the package root:

```ts
import { XmlSlideHelper, XmlRelationshipHelper } from 'pptx-templates';
```

Examples:

- Read all text element IDs on a slide: `new XmlSlideHelper(slideXml).getAllTextElementIds()`
- Get named elements: `new XmlSlideHelper(slideXml).getNamedElements(['p:sp'])`
- Table introspection: `XmlSlideHelper.readTableInfo(element)`
- Relationship targets by type or prefix: `new XmlRelationshipHelper(relsXml).getTargetsByType(type)`

See tests for practical usage:

- [Find all text elements on a slide](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/get-all-text-element-ids.test.ts)
- [Read shape/group info](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/read-shape-info.test.ts)
- [Read group info](https://github.com/DaBorsten/pptx-templates/blob/main/__tests__/read-group-info.test.ts)

### Writing raw XML callbacks

Not every OOXML property has a `modify.*` helper (`cap`/`cmpd` line attributes,
custom geometry, `a:effectLst`, …). Any callback you pass to
`modifyElement`/`addElement` receives the shape's XML element — the `<p:sp>`,
`<p:pic>` or `<p:graphicFrame>` node — so you can edit it directly:

```ts
import { XmlElement } from 'pptx-templates';

slide.modifyElement('MyBox', (element: XmlElement) => {
  // ...manipulate the DOM node...
});
```

Rules for hand-written callbacks:

1. **Scope your lookups.** `element.getElementsByTagName('a:ln')` searches *all*
   descendants of the shape, including text run properties (`a:rPr`) — where
   `a:ln` also occurs. Reach the container first
   (`element.getElementsByTagName('p:spPr')[0]`), then prefer a **direct child**
   scan over another `getElementsByTagName`.
2. **A missing element is the normal case.** If a property was never overridden
   in PowerPoint, it is inherited from the theme/shape style and simply absent
   from the slide XML. Always handle "modify existing" *and* "create new".
3. **Child order follows the schema, not your call order.** Appending in the
   wrong order is what makes PowerPoint show the "repair" prompt on open. For
   `p:spPr` the sequence is `a:xfrm` → geometry (`a:prstGeom`/`a:custGeom`) →
   fill → `a:ln` → `a:effectLst` → `a:scene3d` → `a:sp3d` → `a:extLst`; inside
   `a:ln` it is fill → `a:prstDash` → join (`a:round`/`a:bevel`/`a:miter`) →
   `a:headEnd` → `a:tailEnd`.
4. **Inspect before you guess:** `slide.modifyElement('MyBox', modify.dump)`
   prints the shape's current XML to the console. Do that first when unsure what
   the template actually contains.
5. **A throwing callback rejects `write()`** with a `CallbackError` naming the
   slide and element — unless `continueOnError: true` is set, which logs a
   warning and skips the modification instead (see
   [deferred execution](https://daborsten.github.io/pptx-templates/concepts.md#deferred-execution)).
6. Use `XmlHelper` (exported) for common DOM chores: `XmlHelper.remove(node)`,
   `insertAfter(new, ref)`, `getClosestParent('p:sp', node)`,
   `appendClone(node, parent)`, `dump(node)`.

If a raw callback you wrote turns out to be generally useful, it is a good
candidate for a new `modify.*` helper — see
[contributing/modify-helper.md](https://github.com/DaBorsten/pptx-templates/blob/main/contributing/modify-helper.md)
in the repository.

#### Worked example: shape outline (weight + color)

> Outlines have a dedicated modifier — use `ModifyShapeHelper.setOutline` from
> the [shape helpers](#shape-helpers) for real work. The example is kept because
> it shows the general technique on a realistic property.

```ts
import { Automizer, XmlElement } from 'pptx-templates';

// p:spPr children that must stay AFTER a:ln
const AFTER_LN = ['a:effectLst', 'a:effectDag', 'a:scene3d', 'a:sp3d', 'a:extLst'];
const childByName = (parent: XmlElement, names: string[]) =>
  Array.from(parent.childNodes as any).find((n: any) =>
    names.includes(n.nodeName),
  ) as XmlElement | undefined;

const setOutline =
  (outline: { weight?: number; color?: string }) =>
  (element: XmlElement) => {
    const spPr = element.getElementsByTagName('p:spPr')[0];
    if (!spPr) return;

    // Direct child only — a:ln also lives inside text run properties.
    let ln = childByName(spPr, ['a:ln']);
    if (!ln) {
      ln = spPr.ownerDocument.createElement('a:ln');
      const anchor = childByName(spPr, AFTER_LN);
      anchor ? spPr.insertBefore(ln, anchor) : spPr.appendChild(ln);
    }

    if (outline.weight !== undefined) {
      // a:ln/@w is EMU: 1pt = 12700
      ln.setAttribute('w', String(Math.round(outline.weight * 12700)));
    }

    if (outline.color) {
      const solidFill = ln.ownerDocument.createElement('a:solidFill');
      const srgbClr = ln.ownerDocument.createElement('a:srgbClr');
      srgbClr.setAttribute('val', outline.color.replace('#', '')); // no '#'!
      solidFill.appendChild(srgbClr);

      // Fill is the FIRST child of a:ln — replace whatever fill is there.
      const currentFill = childByName(ln, [
        'a:noFill', 'a:solidFill', 'a:gradFill', 'a:pattFill',
      ]);
      currentFill
        ? ln.replaceChild(solidFill, currentFill)
        : ln.insertBefore(solidFill, ln.firstChild);
    }
  };

slide.modifyElement('MyBox', setOutline({ weight: 2, color: 'FFFFFF' }));
```

Produces `<a:ln w="25400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>`.
Caveat worth knowing: if the shape's existing `a:ln` contains `<a:noFill/>`
(outline explicitly turned off in PowerPoint), setting only the weight yields
`<a:ln w="…"><a:noFill/></a:ln>` — a thick *invisible* line. Set a color too, or
replace the `a:noFill` node.

#### Units reference

OOXML uses no single unit. When writing raw XML:

| What | Unit | Conversion |
|---|---|---|
| Position/size (`a:off`, `a:ext`), line width `a:ln/@w`, corner radius | EMU | 1 cm = 360000 · 1 inch = 914400 · 1 pt = 12700 |
| `modify.setPosition` / `updatePosition` / `setOutline` | same EMU values | helpers `CmToDxa(cm)` / `DxaToCm(v)` (name says Dxa, value is EMU), `PtToEmu(pt)` / `EmuToPt(v)` |
| Rotation (`a:xfrm/@rot`) | 1/60000 degree | 45° = 2700000 |
| Font size (`a:rPr/@sz`, `TextStyle.size`) | 1/100 pt | 18pt = 1800 |
| Percentages (`a:alpha/@val`, `a:lumMod`, …) | 1/1000 % | 50% = 50000 |
| Colors (`a:srgbClr/@val`) | 6-digit hex | `'FF0000'`, never `'#FF0000'` |
| PptxGenJS `slide.generate(...)` | inches | (different world — see [Generate shapes](https://daborsten.github.io/pptx-templates/generation.md)) |

## Output

Calling an output method executes the whole queued modification chain (see [deferred execution](https://daborsten.github.io/pptx-templates/concepts.md#deferred-execution)) and produces the final archive. Always `await` the output call — nothing happens without it, and one output call per Automizer instance.

### write, stream, getJSZip

```ts
// Write the output file.
pres.write('myPresentation.pptx').then((summary) => {
  console.log(summary);
});

// It is also possible to get a ReadableStream.
// stream() accepts JSZip.JSZipGeneratorOptions for 'nodebuffer' type.
const stream = await pres.stream({
  compressionOptions: {
    level: 9,
  },
});
// You can e.g. output the pptx archive to stdout instead of writing a file:
stream.pipe(process.stdout);

// If you need any other output format, you can eventually access
// the underlying JSZip instance:
const finalJSZip = await pres.getJSZip();
// Convert the output to whatever needed:
const base64 = await finalJSZip.generateAsync({ type: 'base64' });
```

By default, a throwing modification callback or an unresolvable element selector rejects `write()` with a typed error (`CallbackError`, `ElementNotFoundError`). Set `continueOnError: true` to log a warning and skip the failing modification instead.

### Track status of automation process

When creating large presentations, you might want to have some information about the current status. Use a custom status tracker:

```ts
import { Automizer, StatusTracker } from 'pptx-templates';

// If you want to track the steps of creation process,
// you can use a custom callback:
const myStatusTracker = (status: StatusTracker) => {
  console.log(status.info + ' (' + status.share + '%)');
};

const automizer = new Automizer({
  // ...
  statusTracker: myStatusTracker,
});
```

### Cleanup and compression flags

The `Automizer` constructor takes a few options that affect the output archive:

```ts
const automizer = new Automizer({
  templateDir: `my/pptx/templates`,
  outputDir: `my/pptx/output`,

  // activate `cleanup` to eventually remove unused files from the archive:
  cleanup: false,

  // Remove all unused placeholders to prevent unwanted overlays:
  cleanupPlaceholders: false,

  // Set a value from 0-9 to specify the zip-compression level.
  // The lower the number, the faster your output file will be ready.
  // Higher compression levels produce smaller files.
  compression: 0,
});
```

If an output file triggers PowerPoint's repair prompt, retry with `cleanup: false` and `cleanupPlaceholders: false` first — see [Troubleshooting](https://daborsten.github.io/pptx-templates/troubleshooting.md).

## Requirements and Limitations

This generator can only be used on the server-side and requires a [Node.js](https://nodejs.org/en/download/package-manager/) environment.

### Shape Types

Most shape types are supported, including connection shapes, tables, charts, diagrams, pictures, video and audio, also several of them in one group. OLE objects (such as an embedded Excel sheet) are copied with their slide, but cannot be added to another slide with `addElement()`. If you encounter any issues, please feel free to [report any issue](https://github.com/DaBorsten/pptx-templates/issues/new).

### Chart Types

Extended chart types, like waterfall or map charts, are basically supported. You might need additional modifiers to handle extended properties, which are not implemented yet. Please help to improve `pptx-templates` and [report](https://github.com/DaBorsten/pptx-templates/issues/new) issues regarding extended charts.

A chart without an embedded workbook (linked data), or with a binary one (`.xlsb`, `.bin`), can be positioned and formatted, but `modify.setChartData()` and the other modifiers that write to the workbook throw an error. A custom callback gets `undefined` as its workbook argument.

### Comments, tags and custom data

`addSlide()` copies classic comments with their authors. Modern (threaded) comments, tags and custom XML data of a slide are not copied. Ink drawings are.

### Animations

Animations are currently out of scope of this library. You might get errors on opening an output .pptx when there are added or removed shapes. This is because `pptx-templates` doesn't synchronize `id`-attributes of animations with the existing shapes on a slide.

### Slide Masters and Layouts

Slide masters and their layouts can be imported, but individual slide layouts cannot be added, modified or removed directly, and layouts must not carry complex content like charts and images. See [Slide Masters and Layouts](https://daborsten.github.io/pptx-templates/masters-layouts.md) for details and workarounds.

### Direct manipulation of elements

It is also important to know that `pptx-templates` is currently limited to _adding_ things to the output presentation. If you require the ability to, for instance, modify a specific element on a slide within an existing presentation and leave the rest untouched, you will need to include all the other slides in the process. Find some workarounds in [Slide Management](https://daborsten.github.io/pptx-templates/slide-management.md#loop-through-the-slides-of-a-presentation).

### PowerPoint version

All testing focuses on PowerPoint 2019 .pptx file format.

## Troubleshooting

If you encounter problems when opening a `.pptx`-file modified by this library, you might worry about PowerPoint not giving any details about the error. It can be hard to find the cause, but there are some things you can check:

- **Broken relation**: There are still unsupported shape types and `pptx-templates` will not copy required relations of those. You can inflate `.pptx` output and check `ppt/slides/_rels/slide[#].xml.rels` files to find possible missing files.
- **Unsupported media**: You can also take a look at the `ppt/media`-directory of an inflated `.pptx`-file. If you discover any unusual file formats, remove or replace the files by one of the [known types](https://github.com/DaBorsten/pptx-templates/blob/main/src/enums/content-type-map.ts).
- **Broken animation**: Pay attention to modified/removed shapes which are part of an animation. In case of doubt, (temporarily) remove all animations from your template. (see [#78](https://github.com/singerla/pptx-automizer/issues/78))
- **Proprietary/Binary contents** (e.g. ThinkCell): Walk through all slides, slideMasters and slideLayouts and seek for hidden Objects. Hit `ALT+F10` to toggle the sidebar.
- **Chart datasheet won't open** If you encounter an error message on opening a chart's datasheet, please make sure that the data table (blue bordered rectangle in worksheet view) of your template starts at cell A:1. If not, open worksheet in Excel mode and edit the table size in the table draft tab.

### Bisecting the repair prompt

If the output opens with a PowerPoint repair prompt and the checks above don't point to a cause:

1. Retry with `cleanup: false` and `cleanupPlaceholders: false`.
2. Remove exotic elements (animations, embedded videos, ThinkCell remnants) from the template.
3. Isolate the failing slide by bisecting your `addSlide` calls — comment out half of them, re-run, and narrow down until the offending slide (or modification) is found.

Another powerful check: run the repo's [OOXML schema validator](https://daborsten.github.io/pptx-templates/testing.md#ooxml-schema-validation-validatepptx) (`bun run validate:pptx`) on your output — it usually names the exact part and element PowerPoint chokes on.

If none of these could help, please don't hesitate to [talk about it](https://github.com/DaBorsten/pptx-templates/issues/new).

### Testing

You can run all unit tests using these commands:

```
bun run test
bun run test-coverage
```

See [Testing and Validation Tools](https://daborsten.github.io/pptx-templates/testing.md) for the full test system — archive invariants, the docs-examples compile gate, schema validation and visual regression.

## Rules for the AI assistant

1. **Always `await` the output call** (`write`/`stream`/`getJSZip`) — nothing
   happens without it. One output call per Automizer instance.
2. **One Automizer instance per presentation build**, a fresh instance per
   output file. Running several instances concurrently in the same process is
   supported.
3. Shape callbacks receive raw XML elements for advanced use, but **prefer the
   `modify.*` helpers** — only fall back to XML manipulation (`XmlHelper`,
   `modify.dump(element)` for debugging) when no helper exists.
4. Slide numbers are **1-based**. Template files are addressed by filename or
   the alias given to `.load()`.
5. `templateDir`/`outputDir` must exist; media loading requires the root
   template to be loaded first.
6. Charts must be **native charts** in the template, tables native tables. A
   grouped-shape "fake table" cannot be filled with `setTable`.
7. If the output opens with a PowerPoint repair prompt: retry with
   `cleanup: false` and `cleanupPlaceholders: false`, remove exotic elements
   (animations, embedded videos, think-cell remnants) from the template, and
   isolate the failing slide by bisecting `addSlide` calls.
8. When a modification doesn't apply, don't guess selector variations:
   `write()` rejects with a typed error (`ElementNotFoundError`,
   `CallbackError`) naming slide and element — list the real shape names via
   `pres.getInfo()` and fix the selector. With `continueOnError: true`,
   failures are only logged and skipped, so check the console output then.
9. Keep data preparation (fetching/transforming) separate from the
   Automizer chain; build plain `ChartData`/`TableData` objects first, then
   apply them in modifiers.
10. Suggested skeleton for any task: *load root → load templates → loop over
    data → addSlide with modifiers → write → log summary*.

## Minimal complete example

```ts
import { Automizer, modify } from 'pptx-templates';

const automizer = new Automizer({
  templateDir: `${__dirname}/templates`,
  outputDir: `${__dirname}/output`,
  removeExistingSlides: true,
  autoImportSlideMasters: true,
});

const regions = [
  { name: 'North', q1: 100, q2: 120 },
  { name: 'South', q1:  80, q2: 140 },
];

const pres = automizer
  .loadRoot('Root.pptx')
  .load('Report.pptx', 'report');

for (const region of regions) {
  pres.addSlide('report', 1, (slide) => {
    slide.modifyElement('Title', modify.setText(`Sales: ${region.name}`));
    slide.modifyElement('Chart', modify.setChartData({
      series: [{ label: 'Revenue' }],
      categories: [
        { label: 'Q1', values: [region.q1] },
        { label: 'Q2', values: [region.q2] },
      ],
    }));
  });
}

const summary = await pres.write('sales-report.pptx');
console.log(`Done: ${summary.slides} slides in ${summary.file}`);
```

More examples: the `__tests__/` directory of the repo covers nearly every
feature (94 runnable scenarios). Full documentation:
https://daborsten.github.io/pptx-templates/ — every page is also served as
Markdown at its URL plus `.md`, indexed in
https://daborsten.github.io/pptx-templates/llms.txt.
Repo: https://github.com/DaBorsten/pptx-templates

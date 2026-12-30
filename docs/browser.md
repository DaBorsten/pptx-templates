---
title: In the Browser
description: Render a template with renderDeck in a web page, from bytes to bytes, with the same result as on the server.
---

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

## Repeated previews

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

## What works and what does not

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

## Fonts for flow()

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

## Untrusted input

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

## Limits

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

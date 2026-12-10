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
renders, the parsed fonts are cached per object.

## Limits

- Logging and `allowedLinkSchemes` follow each render through
  `AsyncLocalStorage` in Node. The browser has none: renders that run at the
  same time may use each other's logger and link schemes. One render at a
  time works as in Node.
- Packing the .pptx deflates with the browser's `CompressionStream`
  (Chrome 103, Firefox 113, Safari 16.4); older browsers fall back to
  JSZip's deflate, about four times slower. Reading the template goes
  through JSZip, so a browser render still takes up to twice as long as in
  Node. The slides are the same, the file's bytes may not be.

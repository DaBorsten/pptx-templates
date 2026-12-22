# AGENTS.md — Working on pptx-templates

A template-based .pptx generator for Node.js and the browser: it opens .pptx
files (ZIP of OOXML parts, held by `jszip` or extracted in `fs` mode), copies
slides, masters and shapes between them, and edits the XML DOM
(`@xmldom/xmldom`) through callback modifiers. Library usage:
[AI-INSTRUCTOR.md](./AI-INSTRUCTOR.md).

Read when it applies:

| Task | File |
|---|---|
| Writing or changing a test | [contributing/testing.md](./contributing/testing.md) |
| Adding a `modify.*` helper | [contributing/modify-helper.md](./contributing/modify-helper.md) |
| Release, dependency update, public API change | [contributing/releases.md](./contributing/releases.md) |
| Reviewing a change | [REVIEW.md](./REVIEW.md) |
| Touching an upstream file, upstream merge | [FORK.md](./FORK.md) |

## Fork rules

Fork of `singerla/pptx-automizer`.

- New features go to `src/extensions/<feature>/`, types included;
  `src/extensions/index.ts` is their only public wiring.
- Don't edit upstream files. A necessary exception (bug fix, dependency
  update) gets a row in FORK.md: it can conflict on the next upstream merge.
- `ROADMAP.md` is empty; "ROADMAP Phase N" in comments means the upstream
  roadmap.
- `gh` needs `-R DaBorsten/pptx-templates`, otherwise it queries upstream.
- What `src/index.ts` exports is semver-stable: renames and behavior changes
  need a deprecation path.

## Commands

Bun installs, typechecks, lints, formats and runs scripts; `tsc` (build) and
Jest run on Node. `src/` must not use Bun APIs. Read `yarn <script>` in
upstream docs as `bun run <script>`. Every `package.json` script must work
from cmd, PowerShell and bash.

- `bun run check`: typecheck, lint, format check, tests. Run before calling
  a change done.
- `bun run test __tests__/<name>.test.ts`: one test (not `npx jest`).
- `bun run build`, `bun run docs:ai` (regenerates `AI-INSTRUCTOR.md`; edit
  `docs/` or `tools/ai-instructor/template.md`, never the file).
- Docker (`docker desktop start`): `bun run validate:pptx` (schema),
  `bun run test:visual`, `bun run render <file.pptx>` (PNGs in
  `__tests__/render-output/<name>/`). CI runs schema and visual checks.
- `bun run check:browser` (browser bundle), `bun run check:powerpoint`
  (Windows with PowerPoint, after the tests).
- Benchmarks: `tools/fork/bench-node.mjs`; `tools/fork/bench-browser.mjs`
  then `tools/fork/run-bench-chrome.mjs`, after `bun run build`.

## Execution model

`addSlide()`, `modifyElement()` and `addElement()` only queue work.
`write()`/`stream()`/`getJSZip()` run `finalizePresentation()`: masters and
layouts, then per slide (copy XML and rels, related content, PptxGenJS,
queued elements, callbacks), then media, `normalizePresentation()` and
`modify()` callbacks on `ppt/presentation.xml`. An error "when writing"
comes from a callback queued earlier: trace `importElements`,
`modifications`, `relModifications`. Shape callback errors reject `write()`
with `CallbackError` unless `continueOnError: true`. Shape types are
detected in `helper/shape-type-detector.ts` and dispatched through
`IShapeAction`.

## Conventions and gotchas

- **Node APIs go through `src/platform`** (`renderDeck` runs in the
  browser). No `fs`, `os`, `crypto`, `zlib`, `stream`, `async_hooks` in
  `src/` (CLI, linter config/watch and `dev.ts` excepted); add to both
  `platform/index.ts` and `index.browser.ts`. `path` is fine; `Buffer` from
  `'buffer'`; no `process`, `__dirname` or `require` at runtime. A file that
  needs Node as a whole gets a `.browser.ts` twin and a `browser` entry in
  package.json.
- **Part paths** from `helper/ppt-paths.ts`, never inline `ppt/...` strings.
  Numbers are 1-based and file-name-driven.
- **Part numbers** from `incrementCounter()`, never from a count: templates
  have gaps. A new kind of numbered part needs its pattern in
  `CountHelper.getHighestPartNumber()`.
- **Relationships:** a copied slide keeps no relationship to a part nobody
  copied (every internal target needs a shape class whose `getAllOnSlide()`
  copies it). An added element brings every part it refers to, from
  `info.sourceArchive`; dropping the tag via `unsupportedTags` is no fix.
  New rel ids are `rId<max+1>-created` (`XmlHelper.getNextRelId`); cleanup
  depends on it.
- **No module-level state**: concurrent `Automizer` instances are supported.
  Exceptions are listed with their reason in `__tests__/module-state.test.ts`,
  which fails on any state not listed.
- **XML cache**: `readXml` parses once per path, `writeXml` updates the
  cache, serialization happens at output; re-reading returns the mutated DOM.
- **Selectors**: shapes are found by name or by creationId; keep both.
- **Child order**: wrong order in `a:pPr`, `a:rPr` and other containers
  makes PowerPoint repair the deck. Use `XmlHelper.insertInSchemaOrder`, or
  `sortChildrenBySchema` when several code paths fill one container.
- **Text is flat**: `txBody` → `a:p` → `a:r`; list nesting is `lvl` (0–8).
- **TypeScript**: `strict` off, `isolatedModules` on (`export type`).
- **Errors**: `throw new Error(...)` in code you touch, no mass conversion.
- German shape and layout names in tests (`'Titel und Inhalt'`) are
  intentional.

## Tests, short

Real decks from `__tests__/pptx-templates/`, assertions on output XML
(`expectXml`), and a test fails without its fix. Details in
[contributing/testing.md](./contributing/testing.md).

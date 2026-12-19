# AGENTS.md — Working on pptx-templates

Guidance for AI agents and new contributors. To learn how to *use* the library,
see [AI-INSTRUCTOR.md](./AI-INSTRUCTOR.md).

## Fork rules (read first)

This is a fork of `singerla/pptx-automizer`. Read [FORK.md](./FORK.md) before
adding anything.

- New features go to `src/extensions/<feature>/`, types included.
- Don't edit upstream files. A necessary exception (bug fix, dependency update)
  gets a row in FORK.md, because it can conflict on the next upstream merge.
- `ROADMAP.md` is empty. "ROADMAP Phase N" in code comments and docs means the
  [upstream roadmap](https://github.com/singerla/pptx-automizer/blob/main/ROADMAP.md).
- `gh` needs `-R DaBorsten/pptx-templates`, otherwise it may query upstream.

## What this library does

A **template-based** .pptx generator for Node.js. It opens existing .pptx files
(ZIP archives of OOXML parts), copies slides, masters and shapes between them,
and mutates the XML DOM (`@xmldom/xmldom`) through callback modifiers. The
archive is held by `jszip`, or extracted to disk in `fs` mode. Shapes made from
scratch go through the PptxGenJS bridge.

## Commands

The fork uses **Bun**: read `yarn <script>` in upstream docs and comments as
`bun run <script>`. Bun installs, type checks, lints, formats and runs scripts
and `src/dev.ts`; `tsc` (build) and Jest run on Node. Keep it that way: `src/` must not use Bun APIs, the package
has to work with any package manager and on Node.

| Task | Command | Notes |
|---|---|---|
| Build | `bun run build` | `tsc` → `dist/`, CJS only |
| All checks | `bun run check` | typecheck, lint, format check, tests |
| Typecheck | `bun run typecheck` | `bun check` (TypeScript 7); Jest uses the 6.0 API (`typescript` alias) |
| Test | `bun run test` | writes real .pptx files to `__tests__/pptx-output/` |
| Single test | `bun run test __tests__/<name>.test.ts` | not `npx jest`: pptxgenjs 4 needs `--experimental-vm-modules` |
| Lint | `bun run lint` | `bun lint`, rules in `.oxlintrc.json` |
| Format check | `bun run format:check` | `bun fmt` with `.prettierrc`, `src/extensions/` only |
| Coverage | `bun run test-coverage` | |
| Dev sandbox | `bun run dev` | watches `src/dev.ts` |
| Docs for AI | `bun run docs:ai` | regenerates `AI-INSTRUCTOR.md` |
| Schema check | `bun run validate:pptx` | needs Docker |
| Visual check | `bun run test:visual` | needs Docker |
| Look at a deck | `bun run render <file.pptx>` | needs Docker; PNGs in `__tests__/render-output/<name>/` |
| PowerPoint check | `bun run check:powerpoint` | Windows with PowerPoint; opens the test outputs, run after the tests |
| Browser bundle | `bun run check:browser` | builds, then bundles `dist/` with esbuild for the browser; fails on any unmapped Node module |

Before calling a change done, run `bun run check`. CI
(`.github/workflows/ci.yml`) also runs the schema and visual checks. Every
`package.json` script must work from cmd, PowerShell and bash.

If the Docker daemon is down, start it with `docker desktop start`.

## Repository map

```
src/
  index.ts           Public API: Automizer, `modify.*`, `read.*`, types
  automizer.ts       Orchestrator (load templates, addSlide, write/stream)
  errors.ts          Typed errors (`CallbackError`, `ElementNotFoundError`, …)
  extensions/        Fork features; index.ts is their only public wiring
  classes/           template.ts (archive wrapper: root/output or source),
                     slide/master/layout/shape; has-shapes.ts is their base and
                     delegates to element-importer, related-content-copier,
                     slide-notes-copier, placeholder-normalizer, content-type-registry
  shapes/            Chart, Image, Diagram, OLEObject, Hyperlink, GenericShape
  helper/            xml-helper.ts, modify-*-helper.ts (`modify.*` factories),
                     multitext pipeline (HTML → DrawingML), content-tracker.ts,
                     media-deduplicator.ts, archive/, generate/ (PptxGenJS)
  types/, interfaces/
__tests__/           Integration tests; templates in pptx-templates/
docs/, website/      Documentation corpus and Docusaurus site
tools/               ai-instructor, fork (upstream sync), validate-pptx, render-pptx
```

## Execution model

`addSlide()`, `modifyElement()` and `addElement()` only **queue** work.
`write()` / `stream()` / `getJSZip()` run `finalizePresentation()`:

1. `writeMasterSlides()`: queued masters and their layouts.
2. `writeSlides()`: per slide, copy XML and `_rels`, copy related content, run
   the PptxGenJS generator, import/modify/remove queued elements, apply
   callbacks, strip unsupported tags.
3. `writeMediaFiles()`, `normalizePresentation()` (slide IDs, optional
   cleanup), then user `modify()` callbacks on `ppt/presentation.xml`.

- An error "when writing" usually comes from a callback queued much earlier.
  Trace `importElements`, `modifications`, `relModifications`.
- Errors in shape callbacks reject `write()` with `CallbackError`.
  `continueOnError: true` opts into log-and-skip.
- Element types are detected by the registry in `helper/shape-type-detector.ts`;
  a new shape type is one entry. Dispatch goes through `IShapeAction`
  (`append`/`modify`/`remove`).

## Conventions and gotchas

- **Node APIs go through `src/platform`**: `renderDeck` runs in the browser
  (docs/browser.md). Don't import `fs`, `os`, `crypto`, `zlib`, `stream` or
  `async_hooks` in `src/` (the CLI, the linter's config/watch and `dev.ts`
  excepted); add what you need to both `platform/index.ts` and
  `index.browser.ts`. `path` is fine (mapped to `path-browserify`); import
  `Buffer` from `'buffer'`; no `process`, `__dirname` or `require` at
  runtime. A file that needs Node as a whole gets a `.browser.ts` twin and a
  `browser` entry in package.json. `__tests__/browser-bundle.test.ts` runs
  the bundle without Node globals.
- **Part paths** come from `helper/ppt-paths.ts` (`PptPaths.slide(n)`, …). Don't
  build `ppt/...` strings inline. Slide/master/layout numbers are 1-based and
  file-name-driven.
- **Part numbers come from `incrementCounter()`**, never from a count: root
  templates have gaps (`removeExistingSlides`, `removeMaster()`, `media<n>`
  next to `image<n>`). `CountHelper` continues above the highest number in
  use; a new kind of numbered part needs its name pattern in
  `CountHelper.getHighestPartNumber()`. Test on a re-loaded output (run 1's
  output as run 2's root).
- **A copied slide must not keep a relationship to a part nobody copied.**
  Every internal relationship in its rels needs a shape class whose
  `getAllOnSlide()` copies the target. Test with default options:
  `assertRelatedContents` copies leftovers and hides the gap.
- **An added element brings every relationship it refers to** (picture fill,
  picture bullets, hyperlinks), from the template the element comes from
  (`info.sourceArchive`). Dropping the tag via `unsupportedTags` is no fix.
- **Relationship IDs**: new rels are `rId<max+1>-created`
  (`XmlHelper.getNextRelId`). Cleanup depends on this.
- **No module-level state**: concurrent `Automizer` instances are supported
  (`__tests__/concurrent-instances.test.ts`). `ContentTracker` hangs on the
  output archive (`archive.contentTracker`, absent on source archives); `log`
  resolves the logger per async call tree. The one exception is
  `template-render/template-cache.ts`: opened templates, compared byte by byte
  on every render.
- **XML cache**: `readXml` parses once per path, `writeXml` only updates the
  cache, serialization happens at output. Re-reading mid-run returns the mutated
  DOM.
- **Selectors**: shapes are found by name or by creationId. Keep both working.
- **Child order matters**: wrong order in `a:pPr`, `a:rPr` and other property
  containers makes PowerPoint offer a repair. Use
  `XmlHelper.insertInSchemaOrder` for one element,
  `XmlHelper.sortChildrenBySchema` when several code paths fill the same
  container (see `PPR_CHILD_ORDER`, `RPR_CHILD_ORDER`).
- **PPTX text is flat**: `txBody` → `a:p` → `a:r`. Inline nesting becomes run
  properties, list nesting the 0-based `lvl` (0–8), nested blocks the innermost
  paragraph.
- **TypeScript**: `strict` is off, `isolatedModules` is on (re-export types with
  `export type`).
- **Errors**: style is mixed. Use `throw new Error(...)` in code you touch, no
  mass conversion.
- German shape and layout names in tests (`'Titel und Inhalt'`) are intentional.

## Adding a new `modify.*` helper

A helper that isn't exported, tested and documented is invisible.

1. **Implement** it in `src/extensions/<feature>/`, curried:
   `(params) => (element: XmlElement): void => {}`. Import upstream internals;
   create nodes through `helper/xml-elements.ts` where a factory fits.
2. **Reuse the vocabulary** in `types/modify-types.ts` and `shape-types.ts`
   (`Color`, `Border`, `TextStyle`, `ShapeCoordinates`, …).
3. **Wire** it in `src/extensions/index.ts`: add it to `extensionModifiers` and
   export new public types. Don't edit `src/index.ts`.
4. **Test** it in `__tests__/<feature>.test.ts`, asserting on the output XML.
5. **Document** it in `docs/<feature>.md`; register a new page in
   `website/sidebars.ts` and `tools/ai-instructor/template.md`; run
   `bun run docs:ai`. Add a `CHANGELOG.md` entry under `## [Unreleased]`.

Pitfalls:

- The element usually isn't there (inherited from theme/master/style). Handle
  both modifying and creating it.
- Scope lookups: `getElementsByTagName('a:ln')` on `p:sp` also finds lines in
  `a:rPr`. Get `p:spPr` first, then its direct children.
- Units differ: EMU for geometry and line width (1 pt = 12700, 1 cm = 360000),
  1/60000° rotation, 1/100 pt font size, 1/1000 % percentages. Document the unit
  of each parameter.

## Testing rules

- Tests build a real deck from `__tests__/pptx-templates/` (reuse these, avoid
  new binaries) and write to `__tests__/pptx-output/`.
- **Assert on XML**, not just slide counts: `expectXml(outputFile, partPath)`
  from `__tests__/helpers/expect-xml.ts`. Every bug fix adds the assertion that
  would have caught it. Colors are uppercase hex in output; row `label`s are not
  cell text.
- **Package invariants** run on every archive a test writes
  (`helpers/setup-pptx-invariants.ts`). A failure means a broken deck. Wrap an
  intentionally broken `write()` in `withoutPptxInvariants(...)`. Promote a
  `knownIssues` entry to an error only together with the library fix.
- **Schema check**: never add to `tools/validate-pptx/allowlist.json` to silence
  an error your change introduced; remove an entry together with its fix.
- **Visual check**: detects change, not correctness (LibreOffice is not
  PowerPoint). For an intended change, regenerate baselines with
  `UPDATE_BASELINES=1` in the same PR. Keep the golden decks in
  `__tests__/visual/` few and small (1–5 slides, Liberation/Carlito fonts). Any
  change to `tools/render-pptx/Dockerfile` invalidates all baselines.
- **Docs examples compile**: every ` ```ts ` block in `README.md`,
  `AI-INSTRUCTOR.md` and `docs/` is typechecked. Mark partial snippets
  ` ```ts ignore `. Add to `helpers/docs-example-context.d.ts` only for docs-wide
  conventions.
- **`AI-INSTRUCTOR.md` is generated**: edit `docs/` or
  `tools/ai-instructor/template.md`, never the file itself. A test fails on
  drift.
- To see what a change does to a slide, `bun run render` the output deck and
  open the PNGs. Same renderer as the visual check, so same limits.
- If PowerPoint correctness is in doubt, run `check:powerpoint`. It only finds
  files PowerPoint refuses, so for looks name the output file to open.

## Public API stability

What `src/index.ts` exports (including the extensions) is semver-stable:
additions are fine, renames and behavior changes need a deprecation path.
Internals (`XmlHelper`, `HasShapes`, shape classes) may be refactored if
`modify.*` signatures stay.

## Releases and dependency updates

Releases go through a branch and PR, then a tag on `main` (see FORK.md,
"Releasing").

Dependabot (`.github/dependabot.yml`) opens grouped security PRs for npm and a
monthly version PR for GitHub Actions. The lockfile isn't published, so only a
`package.json` range change reaches users:

- `/website` and root dev dependencies: merge if CI is green.
- Root runtime dependencies: raise the range in `package.json`, add
  `### Security` under `## [Unreleased]` in `CHANGELOG.md`, release a patch.
  `resolutions` entries aren't published either.

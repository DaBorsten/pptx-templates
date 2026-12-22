# Testing rules

Read before writing or changing a test. AGENTS.md has the short version.

- Tests build a real deck from `__tests__/pptx-templates/` (reuse these, avoid
  new binaries) and write to `__tests__/pptx-output/`.
- **Assert on XML**, not just slide counts: `expectXml(outputFile, partPath)`
  from `__tests__/helpers/expect-xml.ts`. Every bug fix adds the assertion that
  would have caught it. Colors are uppercase hex in output; row `label`s are not
  cell text.
- **A test must fail without its fix.** Revert the fix (or disable the fast
  path) locally once and watch the test fail. A fast path or cache gets a
  test that shows it was taken (a counter, kept compressed bytes), not only
  that the output is equal.
- **Fast paths meet real files.** Test what compares text or bytes with the
  templates in `__tests__/pptx-templates/` as PowerPoint saved them (CRLF
  after the declaration, BOMs, UTF-16), not only with decks Automizer or
  JSZip wrote.
- **Weak caches** (`WeakMap`, `WeakRef`) get a test with
  `collectGarbage()` from `__tests__/helpers/gc.ts` that holds the cached
  object only through a `WeakRef`.
- **Template values are untrusted**: a CRC, size or offset copied from a
  template into the output is checked first; every value written to a
  binary field is checked against its width.
- **Part numbers**: test on a re-loaded output (run 1's output as run 2's
  root).
- **Relationships**: test with default options; `assertRelatedContents`
  copies leftovers and hides gaps.
- **Package invariants** run on every archive a test writes
  (`__tests__/helpers/setup-pptx-invariants.ts`). A failure means a broken
  deck. Wrap an intentionally broken `write()` in
  `withoutPptxInvariants(...)`. Promote a `knownIssues` entry to an error
  only together with the library fix.
- **Schema check**: never add to `tools/validate-pptx/allowlist.json` to
  silence an error your change introduced; remove an entry together with its
  fix.
- **Visual check**: detects change, not correctness (LibreOffice is not
  PowerPoint). For an intended change, regenerate baselines with
  `UPDATE_BASELINES=1` in the same PR. Keep the golden decks in
  `__tests__/visual/` few and small (1–5 slides, Liberation/Carlito fonts).
  Any change to `tools/render-pptx/Dockerfile` invalidates all baselines.
- **Docs examples compile**: every ` ```ts ` block in `README.md`,
  `AI-INSTRUCTOR.md` and `docs/` is typechecked. Mark partial snippets
  ` ```ts ignore `. Add to `__tests__/helpers/docs-example-context.d.ts` only
  for docs-wide conventions.
- To see what a change does to a slide, `bun run render` the output deck and
  open the PNGs. Same renderer as the visual check, so same limits.
- If PowerPoint correctness is in doubt, run `bun run check:powerpoint`. It
  only finds files PowerPoint refuses, so for looks name the output file to
  open.
